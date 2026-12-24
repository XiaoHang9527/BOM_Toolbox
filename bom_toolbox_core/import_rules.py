"""Pure import rules shared by the preview, checker, comparison and swap."""
import re
import unicodedata

DEFAULT_DNP = ("DNP", "DNI", "不贴", "不贴装", "不装", "未贴装", "Do Not Populate", "Do Not Install")
STATUS_NAMES = ("贴装状态", "装配状态", "贴装", "是否贴装", "装配", "是否装配", "Mount", "Populate",
                "Fit", "Fitted", "Assembly Status", "DNP", "DNI", "不贴装")
MAX_RANGE = 10000
_RANGE = re.compile(r"(?<![^,;，；、\s])([a-zA-Z]+)([0-9]+)[ \t]*[-~～–－][ \t]*([a-zA-Z]+)([0-9]+)(?=$|[,;，；、\s])")


def normalized(text):
    return unicodedata.normalize("NFKC", str(text)).strip().casefold()


def default_status(labels):
    names = {normalized(n) for n in STATUS_NAMES}
    hit = [i for i, label in enumerate(labels) if normalized(label) in names]
    return hit[0] if len(hit) == 1 else None


def default_tokens(label):
    extra = ()
    if normalized(label) in {"dnp", "dni", "不贴装"}:
        extra = ("1", "Y", "Yes", "True", "是")
    elif normalized(label) in {"是否贴装", "是否装配", "populate", "mount", "fitted", "fit", "贴装", "装配"}:
        extra = ("0", "N", "No", "False", "否")
    return (*DEFAULT_DNP, *extra)


def expand(text):
    """Only explicit same-prefix ascending ranges. Keep single pin labels such as J1-2."""
    count = 0

    def replace(match):
        nonlocal count
        prefix, first, other, last = match.groups()
        if prefix != other or len(first) > 12 or len(last) > 12:
            raise ValueError(f"位号范围 {match.group(0)} 不明确，请检查前缀或关闭范围展开。")
        a, b = int(first), int(last)
        count += b - a + 1
        if a > b or count > MAX_RANGE:
            raise ValueError(f"位号范围 {match.group(0)} 倒序或单行超过 {MAX_RANGE} 个，请核对。")
        padded = (first.startswith("0") and len(first) > 1) or (last.startswith("0") and len(last) > 1)
        if padded and len(first) != len(last):
            raise ValueError(f"位号范围 {match.group(0)} 的补零位数不一致，请核对。")
        width = len(first) if padded else 0
        return ",".join(prefix + str(i).zfill(width) for i in range(a, b + 1))

    return _RANGE.sub(replace, str(text))


def apply_rules(frame, mapped, options):
    """Keep physical row numbers so downstream filtering and sorting remain traceable."""
    if "reference" not in mapped:
        return
    lines = frame.attrs["source_rows"]
    status = options.get("dnp_column", default_status(frame.columns))
    dnp = []
    if status is not None:
        if not isinstance(status, int) or not 0 <= status < len(frame.columns):
            raise ValueError("贴装状态列不存在，请重新选择。")
        tokens = options.get("dnp_tokens", default_tokens(frame.columns[status]))
        marks = {normalized(t) for t in tokens if normalized(t)}
        dnp = [n for n, v in zip(lines, frame.iloc[:, status]) if normalized(v) in marks]
    changes = []
    if options.get("expand_ranges", True):
        column = mapped["reference"]
        output = []
        for line, value in zip(lines, frame[column]):
            try:
                expanded = expand(value)
            except ValueError as exc:
                raise ValueError(f"工作表「{frame.attrs['sheet']}」第 {line} 行，{exc}") from exc
            if expanded != value:
                changes.append(line)
            output.append(expanded)
        frame[column] = output
    frame.attrs.update(dnp_rows=dnp, expanded_rows=changes)

