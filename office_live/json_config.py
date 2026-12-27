"""Edit one server in JSON/JSONC without reformatting other settings."""
import json
import re

_TOKEN = re.compile(r'"(?:[^"\\]|\\.)*"|//[^\r\n]*|/\*.*?\*/', re.S)
_TRAILING = re.compile(r'"(?:[^"\\]|\\.)*"|,(?=\s*[}\]])', re.S)
_DECODER = json.JSONDecoder()


def _mask(match):
    token = match.group()
    return token if token.startswith('"') else " " * len(token)


def _clean(text):
    # Same offsets as the source, including strings containing // or /*.
    source = _TOKEN.sub(_mask, text)

    def trailing(match):
        if match.group() == ",":
            pos = match.start() - 1
            while pos >= 0 and source[pos].isspace():
                pos -= 1
            if pos < 0 or source[pos] in "{[,":
                raise ValueError("Лишняя запятая в JSON")
        return _mask(match)

    return _TRAILING.sub(trailing, source)


def _unique(pairs):
    obj = dict(pairs)
    if len(obj) != len(pairs):
        raise ValueError("Повторяющиеся ключи в конфигурации; исправьте вручную")
    return obj


def parse(text):
    return json.loads(_clean(text), object_pairs_hook=_unique) if text.strip() else {}


def _skip(source, pos):
    return re.compile(r"\s*").match(source, pos).end()


def edit(text, keys, value, expected):
    if not text.strip():
        return json.dumps(expected, ensure_ascii=False, indent=2)
    source = _TOKEN.sub(_mask, text)
    clean = _TRAILING.sub(_mask, source)
    start = _skip(clean, 0)
    for depth, key in enumerate(keys):
        pos = _skip(clean, start + 1)
        previous = None
        while clean[pos] != "}":
            name, colon = _DECODER.raw_decode(clean, pos)
            begin = _skip(clean, _skip(clean, colon) + 1)
            if name == key and depth + 1 < len(keys):
                start = begin
                break
            _, end = _DECODER.raw_decode(clean, begin)
            comma = _skip(source, end)
            if name == key:
                if value is not None:
                    result = text[:begin] + json.dumps(value, ensure_ascii=False) + text[end:]
                elif source[comma] == ",":
                    result = text[:pos] + text[end:comma] + text[comma + 1:]
                else:
                    prefix = text[:pos] if previous is None else text[:previous] + text[previous + 1:pos]
                    result = prefix + text[end:]
                break
            if source[comma] == "}":
                pos = comma
            else:
                previous, pos = comma, _skip(clean, comma + 1)
        else:
            for part in reversed(keys[depth:]):
                value = {part: value}
            addition = json.dumps(value, ensure_ascii=False)[1:-1]
            if clean[_skip(clean, start + 1)] != "}":
                addition += ", "
            result = text[:start + 1] + addition + text[start + 1:]
            break
        if depth + 1 == len(keys):
            break
    if parse(result) != expected:
        raise ValueError("Не удалось сохранить остальные настройки JSON; исправьте вручную")
    return result
