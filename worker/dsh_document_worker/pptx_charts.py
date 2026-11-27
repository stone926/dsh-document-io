from itertools import islice

from .exhaustion import handling_memory_exhaustion
from .pptx_tables import table_cell, table_record

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
MAX_CHART_CELLS = 20000
CACHE_PATHS = (
    C + "numRef/" + C + "numCache", C + "strRef/" + C + "strCache", C + "numLit", C + "strLit",
)
POINT_CHARTS = frozenset({C + "scatterChart", C + "bubbleChart"})


def _cached_points(field):
    cache = next((node for path in CACHE_PATHS if (node := field.find(path)) is not None), None)
    if cache is None:
        raise ValueError("missing supported chart cache")
    count_element = cache.find(C + "ptCount")
    count = int(count_element.get("val", "")) if count_element is not None else None
    if count is not None and not 0 <= count <= MAX_CHART_CELLS:
        raise ValueError("invalid chart point count")
    points = {}
    for point in cache.iterfind(C + "pt"):
        index = int(point.get("idx", ""))
        if not 0 <= index < (MAX_CHART_CELLS if count is None else count) or index in points:
            raise ValueError("invalid chart point index")
        points[index] = point.findtext(C + "v", default="")
    return (max(points, default=-1) + 1 if count is None else count), points


def _series_name(series):
    field = series.find(C + "tx")
    if field is None:
        return ""
    return field.findtext(C + "v") or field.findtext(C + "strRef/" + C + "strCache/" + C + "pt/" + C + "v", default="")


def _dimensions(series):
    columns = [("xVal", "X"), ("yVal", "Y")]
    if series.getparent().tag == C + "bubbleChart":
        columns.append(("bubbleSize", "Size"))
    return columns


def _chart_columns(series):
    multidimensional = [item.getparent().tag in POINT_CHARTS for item in series]
    if any(multidimensional):
        if not all(multidimensional):
            raise ValueError("incompatible chart dimensions")
        for index, item in enumerate(series, 1):
            name = _series_name(item) or f"Series {index}"
            for tag, axis in _dimensions(item):
                field = item.find(C + tag)
                if field is None:
                    raise ValueError("missing chart axis")
                yield f"{name} ({axis})", _cached_points(field)
        return

    categories = None
    for item in series:
        field = item.find(C + "cat")
        if field is not None:
            points = _cached_points(field)
            if categories is not None and points != categories:
                raise ValueError("incompatible chart categories")
            categories = points
    yield "", categories or (0, {})
    for item in series:
        field = item.find(C + "val")
        if field is None:
            raise ValueError("missing chart values")
        yield _series_name(item), _cached_points(field)


def chart_title(chart):
    try:
        return chart.chart_title.text_frame.text.strip() if chart.has_title else ""
    except (AttributeError, IndexError, KeyError, TypeError, ValueError, NotImplementedError):
        if handling_memory_exhaustion():
            raise
        return ""


def chart_table(chart, page, box, source_object):
    plot = chart._element.find(C + "chart/" + C + "plotArea")
    if plot is None:
        return None
    series = list(islice(plot.iterfind("*/" + C + "ser"), MAX_CHART_CELLS))
    if not series or len(series) >= MAX_CHART_CELLS:
        return None
    rows, columns = 0, []
    try:
        for name, (count, points) in _chart_columns(series):
            rows = max(rows, count)
            columns.append((name, points))
            if (rows + 1) * len(columns) > MAX_CHART_CELLS:
                return None
    except ValueError:
        return None
    if not rows or not any(points for _, points in columns):
        return None
    cells = [table_cell(0, column, name) for column, (name, _) in enumerate(columns)]
    categorical = series[0].getparent().tag not in POINT_CHARTS
    for row in range(rows):
        cells.extend(table_cell(row + 1, column, values.get(row, ""), row_header=categorical and column == 0)
                     for column, (_, values) in enumerate(columns))
    return table_record(page, box, rows + 1, len(columns), cells, source_object,
                        reconstruction=dict(method="chart-series-data"), geometryTrusted=False)
