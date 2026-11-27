import ast
from io import StringIO
import json
import sys
import tokenize


def utf16_length(text):
    return len(text.encode('utf-16-le')) // 2


def comment_ranges(file, source):
    lines = source.split('\n')
    starts = [0]
    for line in lines:
        starts.append(starts[-1] + utf16_length(line) + 1)

    def offset(line, character_column):
        return starts[line - 1] + utf16_length(lines[line - 1][:character_column])

    def ast_offset(line, byte_column):
        prefix = lines[line - 1].encode('utf-8')[:byte_column].decode('utf-8')
        return starts[line - 1] + utf16_length(prefix)

    for token in tokenize.generate_tokens(StringIO(source).readline):
        if token.type == tokenize.COMMENT:
            yield {'start': offset(*token.start), 'end': offset(*token.end)}

    docstring_owners = (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)
    for node in ast.walk(ast.parse(source, filename=file)):
        if isinstance(node, docstring_owners) and ast.get_docstring(node, clean=False) is not None:
            expression = node.body[0]
            yield {
                'start': ast_offset(expression.lineno, expression.col_offset),
                'end': ast_offset(expression.end_lineno, expression.end_col_offset),
                'kind': 'Python docstring',
            }


if sys.version_info < (3, 12):
    sys.exit('Comment lint requires Python 3.12+. Set DSH_DOCUMENT_PYTHON to a compatible executable.')

results = []
for entry in json.loads(sys.stdin.buffer.read()):
    path = entry['file']
    try:
        results.append([path, list(comment_ranges(path, entry['source']))])
    except (SyntaxError, tokenize.TokenError, UnicodeError) as error:
        sys.exit(f'{path}: Python comment parser failed: {error}')
print(json.dumps(results))
