CUT_INSET = 0.15
CONTAINER_SHARE = 0.6
SPANNER_WIDTH_SHARE = 0.8
MAX_CUT_DEPTH = 48
VERTICAL, HORIZONTAL = 1, 0


def _cut(items, axis):
    spans = []
    for item in items:
        low, high = item[1][axis], item[1][axis + 2]
        inset = (high - low) * CUT_INSET
        spans.append((low + inset, high - inset, item))
    spans.sort(key=lambda span: (span[0], span[2][0]))
    runs, reach = [], None
    for low, high, item in spans:
        if reach is None or low >= reach:
            runs.append([])
            reach = high
        else:
            reach = max(reach, high)
        runs[-1].append(item)
    return runs


def _area(box):
    return max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])


def _rows(items, row_tolerance):
    ordered, row, previous = [], [], None
    for item in sorted(items, key=lambda item: (item[1][1], item[0])):
        if row and item[1][1] - previous > row_tolerance:
            ordered.extend(sorted(row, key=lambda item: (item[1][0], item[0])))
            row = []
        row.append(item)
        previous = item[1][1]
    ordered.extend(sorted(row, key=lambda item: (item[1][0], item[0])))
    return ordered


def _uncut(items, row_tolerance, depth):
    ordered = []
    while len(items) > 1:
        span = (min(item[1][0] for item in items), min(item[1][1] for item in items),
                max(item[1][2] for item in items), max(item[1][3] for item in items))
        largest = max(items, key=lambda item: (_area(item[1]), -item[0]))
        if not _area(span) or _area(largest[1]) < CONTAINER_SHARE * _area(span):
            break
        ordered.append(largest)
        items = [item for item in items if item is not largest]
        if len(_cut(items, VERTICAL)) > 1 or len(_cut(items, HORIZONTAL)) > 1:
            return ordered + _order(items, row_tolerance, depth + 1)
    return ordered + _rows(items, row_tolerance)


def _gap(runs, axis):
    widest = None
    for previous, following in zip(runs, runs[1:]):
        distance = min(item[1][axis] for item in following) - max(item[1][axis + 2] for item in previous)
        widest = distance if widest is None else max(widest, distance)
    return widest


def _band_regions(items, bands):
    width = max(box[2] for _, box in items) - min(box[0] for _, box in items)
    markers = {index for index, band in enumerate(bands) if width > 0 and len(band) == 1
               and band[0][1][2] - band[0][1][0] >= width * SPANNER_WIDTH_SHARE}
    if not markers:
        return bands
    regions, combined = [], []
    for index, band in enumerate(bands):
        if index not in markers:
            combined.extend(band)
            continue
        if combined:
            regions.append(combined)
            combined = []
        regions.append(band)
    if combined:
        regions.append(combined)
    return regions


def _order(items, row_tolerance, depth=0):
    if len(items) <= 1:
        return list(items)
    if depth > MAX_CUT_DEPTH:
        return _rows(items, row_tolerance)
    bands, columns = _cut(items, VERTICAL), _cut(items, HORIZONTAL)
    if len(bands) > 1 and (len(columns) == 1 or _gap(bands, VERTICAL) >= _gap(columns, HORIZONTAL)):
        return [item for band in _band_regions(items, bands) for item in _order(band, row_tolerance, depth + 1)]
    if len(columns) > 1:
        return [item for column in columns for item in _order(column, row_tolerance, depth + 1)]
    return _uncut(items, row_tolerance, depth)


def reading_order(boxes, row_tolerance=0):
    placed = [(index, box) for index, box in enumerate(boxes) if box is not None]
    unplaced = [index for index, box in enumerate(boxes) if box is None]
    return [index for index, _ in _order(placed, row_tolerance)] + unplaced
