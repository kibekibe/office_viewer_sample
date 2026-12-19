"""Excel の表示形式 (number_format) を簡易的に再現する。"""
from __future__ import annotations

import datetime as dt
import re

_COLOR_RE = re.compile(r"\[(black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)\]", re.I)
_COND_RE = re.compile(r"\[[<>=][^\]]*\]")
_LOCALE_RE = re.compile(r"\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]")

# openpyxl は組み込み書式を英語ロケールの文字列で返すので日本語表示に寄せる
_LOCALE_OVERRIDES = {
    "mm-dd-yy": "yyyy/m/d",
    "m/d/yy h:mm": "yyyy/m/d h:mm",
    "d-mmm-yy": "d-mmm-yy",
}

_EPOCH = dt.datetime(1899, 12, 30)
_ERAS = [  # (開始日, 名前, 略称, 英字)
    (dt.date(2019, 5, 1), "令和", "令", "R"),
    (dt.date(1989, 1, 8), "平成", "平", "H"),
    (dt.date(1926, 12, 25), "昭和", "昭", "S"),
    (dt.date(1912, 7, 30), "大正", "大", "T"),
    (dt.date(1868, 1, 1), "明治", "明", "M"),
]
_JP_WEEK = "月火水木金土日"
_EN_WEEK = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_EN_MONTH = ["January", "February", "March", "April", "May", "June", "July",
             "August", "September", "October", "November", "December"]


def format_value(value, fmt: str | None) -> tuple[str, str | None]:
    """(表示文字列, 色名 or None) を返す。"""
    if value is None:
        return "", None
    fmt = _LOCALE_OVERRIDES.get(fmt or "General", fmt or "General")
    try:
        if isinstance(value, bool):
            return ("TRUE" if value else "FALSE"), None
        if isinstance(value, (dt.datetime, dt.date, dt.time, dt.timedelta)):
            return _format_datetime(value, _pick_section(fmt, 1)[0]), None
        if isinstance(value, (int, float)):
            return _format_number(value, fmt)
    except Exception:
        pass
    return str(value), None


def _split_sections(fmt: str) -> list[str]:
    secs, cur, i, in_q = [], "", 0, False
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            in_q = not in_q
        elif ch == "\\" and not in_q and i + 1 < len(fmt):
            cur += fmt[i:i + 2]
            i += 2
            continue
        elif ch == ";" and not in_q:
            secs.append(cur)
            cur = ""
            i += 1
            continue
        cur += ch
        i += 1
    secs.append(cur)
    return secs


def _pick_section(fmt: str, v) -> tuple[str, bool]:
    """値に対応するセクションと、符号を外したかどうかを返す。"""
    secs = _split_sections(fmt)
    if isinstance(v, (int, float)):
        if v < 0 and len(secs) >= 2 and secs[1]:
            return secs[1], True
        if v == 0 and len(secs) >= 3:
            return secs[2], False
    return secs[0], False


def _general(v) -> str:
    if isinstance(v, int):
        return str(v)
    if v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    s = f"{v:.10g}"
    if "e" in s:
        mant, exp = s.split("e")
        s = f"{float(mant):.5g}E{exp[0]}{exp[1:].zfill(2)}"
    return s


def _strip_literals(sec: str) -> str:
    """引用符内やエスケープを除いた '書式記号だけ' の文字列。"""
    out, i, in_q = "", 0, False
    while i < len(sec):
        ch = sec[i]
        if ch == '"':
            in_q = not in_q
        elif in_q:
            pass
        elif ch in "\\_*" and i + 1 < len(sec):
            i += 2
            continue
        elif ch == "[":
            j = sec.find("]", i)
            inner = sec[i + 1:j] if j > 0 else ""
            if inner.lower().strip("hms") == "":  # [h] [mm] などの経過時間
                out += inner
            i = j + 1 if j > 0 else len(sec)
            continue
        else:
            out += ch
        i += 1
    return out


def _is_date_section(sec: str) -> bool:
    core = _strip_literals(sec).lower()
    if "general" in core:
        return False
    core = core.replace("am/pm", "").replace("a/p", "")
    core = re.sub(r"s+\.0+", "s", core)  # 秒の小数部 (ss.000)
    if re.search(r"[0#?]", core):  # 数値プレースホルダがあれば数値書式 (0.00E+00 含む)
        return False
    return bool(re.search(r"[ydhsmge]|aaa", core))


def _format_number(v, fmt: str) -> tuple[str, str | None]:
    if fmt.lower() == "general":
        return _general(v), None
    sec, negated = _pick_section(fmt, v)
    color = None
    m = _COLOR_RE.search(sec)
    if m:
        color = m.group(1).lower()
    sec = _COLOR_RE.sub("", sec)
    sec = _COND_RE.sub("", sec)
    sec = _LOCALE_RE.sub(lambda mm: '"' + mm.group(1) + '"', sec)
    if negated:
        v = -v
    if sec.strip().lower() == "general" or not sec.strip():
        return (_general(v) if sec.strip() else ""), color
    if _is_date_section(sec):
        return _format_datetime(_EPOCH + dt.timedelta(days=float(v)), sec), color
    if "@" in _strip_literals(sec) and not re.search(r"[0#?]", _strip_literals(sec)):
        return _general(v), color

    # トークン化: (種類, 文字)
    tokens, i, in_q = [], 0, False
    while i < len(sec):
        ch = sec[i]
        if ch == '"':
            j = sec.find('"', i + 1)
            j = len(sec) if j < 0 else j
            tokens.append(("lit", sec[i + 1:j]))
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(sec):
            tokens.append(("lit", sec[i + 1]))
            i += 2
            continue
        if ch == "_" and i + 1 < len(sec):
            tokens.append(("lit", " "))
            i += 2
            continue
        if ch == "*" and i + 1 < len(sec):
            i += 2
            continue
        if ch in "0#?.,%":
            tokens.append(("num", ch))
        elif ch in "Ee" and i + 1 < len(sec) and sec[i + 1] in "+-":
            tokens.append(("num", "E"))
            tokens.append(("num", sec[i + 1]))
            i += 2
            continue
        else:
            tokens.append(("lit", ch))
        i += 1

    num_idx = [k for k, t in enumerate(tokens) if t[0] == "num" and t[1] in "0#?"]
    if not num_idx:
        return "".join(t[1] for t in tokens), color
    first, last = num_idx[0], num_idx[-1]
    prefix = "".join(t[1] for t in tokens[:first] if t[0] == "lit" or t[1] == "%")
    suffix = "".join(t[1] for t in tokens[last + 1:] if t[0] == "lit" or t[1] == "%")
    core = "".join(t[1] for t in tokens[first:last + 1] if t[0] == "num")
    trailing = "".join(t[1] for t in tokens[last + 1:] if t[0] == "num")
    if "%" in sec.replace('"%"', ""):
        v = v * 100
    v = v / (1000 ** trailing.count(","))

    sign = "-" if v < 0 and not negated else ""
    v = abs(v)
    if "E" in core:
        mant = core.split("E")[0]
        dec = len(mant.split(".")[1]) if "." in mant else 0
        s = f"{v:.{dec}E}"
        m_, e_ = s.split("E")
        return sign + prefix + f"{m_}E{e_[0]}{e_[1:].zfill(2)}" + suffix, color

    int_pat, _, dec_pat = core.partition(".")
    decimals = sum(1 for c in dec_pat if c in "0#?")
    min_dec = dec_pat.count("0")
    thousands = "," in int_pat
    s = f"{v:,.{decimals}f}" if thousands else f"{v:.{decimals}f}"
    ip, _, dp = s.partition(".")
    while len(dp) > min_dec and dp.endswith("0"):
        dp = dp[:-1]
    min_int = int_pat.count("0")
    if ip == "0" and min_int == 0:
        ip = ""
    elif min_int > len(ip.replace(",", "")):
        ip = ip.zfill(min_int)
    s = ip + ("." + dp if dp else "")
    if "." in core and not dp and decimals > 0:  # '#.##' に整数 → '5.'
        s = ip + "."
    return sign + prefix + s + suffix, color


def _era(d: dt.date):
    for start, name, short, letter in _ERAS:
        if d >= start:
            return name, short, letter, d.year - start.year + 1
    return "", "", "", d.year


def _format_datetime(v, sec: str) -> str:
    if isinstance(v, dt.timedelta):
        total = v
        v = _EPOCH + v
    else:
        total = None
        if isinstance(v, dt.time):
            v = dt.datetime.combine(_EPOCH.date(), v)
        elif not isinstance(v, dt.datetime):
            v = dt.datetime.combine(v, dt.time())
    sec = _COLOR_RE.sub("", sec)
    sec = _COND_RE.sub("", sec)
    sec = _LOCALE_RE.sub(lambda mm: '"' + mm.group(1) + '"', sec)
    if not sec or sec.lower() == "general" or not _is_date_section(sec):
        if v.time() == dt.time() and total is None:
            return f"{v.year}/{v.month}/{v.day}"
        return f"{v.year}/{v.month}/{v.day} {v.hour}:{v.minute:02d}"

    # トークン化
    tokens: list[list] = []
    i, low = 0, sec.lower()
    while i < len(sec):
        ch, lc = sec[i], low[i]
        if ch == '"':
            j = sec.find('"', i + 1)
            j = len(sec) if j < 0 else j
            tokens.append(["lit", sec[i + 1:j]])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(sec):
            tokens.append(["lit", sec[i + 1]])
            i += 2
            continue
        if ch == "_" and i + 1 < len(sec):
            tokens.append(["lit", " "])
            i += 2
            continue
        if ch == "*" and i + 1 < len(sec):
            i += 2
            continue
        if ch == "[":
            j = sec.find("]", i)
            inner = low[i + 1:j] if j > 0 else ""
            if inner and inner[0] in "hms" and inner.strip(inner[0]) == "":
                tokens.append(["elapsed", inner])
            i = j + 1 if j > 0 else len(sec)
            continue
        if low.startswith("am/pm", i):
            tokens.append(["ampm", "AM/PM"])
            i += 5
            continue
        if low.startswith("a/p", i):
            tokens.append(["ampm", "A/P"])
            i += 3
            continue
        if lc in "ymdhsgea":
            j = i
            while j < len(sec) and low[j] == lc:
                j += 1
            tokens.append([lc, j - i])
            i = j
            continue
        if ch == "." and tokens and tokens[-1][0] == "s" and i + 1 < len(sec) and sec[i + 1] == "0":
            j = i + 1
            while j < len(sec) and sec[j] == "0":
                j += 1
            tokens.append(["frac", j - i - 1])
            i = j
            continue
        tokens.append(["lit", ch])
        i += 1

    # m が分か月かを判定
    kinds = [t[0] for t in tokens]
    for k, t in enumerate(tokens):
        if t[0] != "m" or t[1] > 2:
            continue
        prev = next((kinds[x] for x in range(k - 1, -1, -1) if kinds[x] not in ("lit",)), None)
        nxt = next((kinds[x] for x in range(k + 1, len(kinds)) if kinds[x] not in ("lit",)), None)
        if prev in ("h", "elapsed") or nxt in ("s", "frac"):
            t[0] = "min"

    has_ampm = "ampm" in kinds
    era_name, era_short, era_letter, era_year = _era(v.date())
    out = []
    for kind, n in tokens:
        if kind == "lit":
            out.append(n)
        elif kind == "y":
            out.append(f"{v.year % 100:02d}" if n <= 2 else str(v.year))
        elif kind == "m":
            if n == 1:
                out.append(str(v.month))
            elif n == 2:
                out.append(f"{v.month:02d}")
            elif n == 3:
                out.append(_EN_MONTH[v.month - 1][:3])
            elif n == 4:
                out.append(_EN_MONTH[v.month - 1])
            else:
                out.append(_EN_MONTH[v.month - 1][0])
        elif kind == "min":
            out.append(f"{v.minute:02d}" if n >= 2 else str(v.minute))
        elif kind == "d":
            if n == 1:
                out.append(str(v.day))
            elif n == 2:
                out.append(f"{v.day:02d}")
            elif n == 3:
                out.append(_EN_WEEK[v.weekday()][:3])
            else:
                out.append(_EN_WEEK[v.weekday()])
        elif kind == "a":
            out.append(_JP_WEEK[v.weekday()] + ("曜日" if n >= 4 else ""))
        elif kind == "h":
            h = v.hour
            if has_ampm:
                h = h % 12 or 12
            out.append(f"{h:02d}" if n >= 2 else str(h))
        elif kind == "s":
            out.append(f"{v.second:02d}" if n >= 2 else str(v.second))
        elif kind == "frac":
            out.append("." + f"{v.microsecond:06d}"[:n])
        elif kind == "ampm":
            am = v.hour < 12
            out.append(("AM" if am else "PM") if n == "AM/PM" else ("A" if am else "P"))
        elif kind == "g":
            out.append(era_name if n >= 3 else era_short if n == 2 else era_letter)
        elif kind == "e":
            out.append(f"{era_year:02d}" if n >= 2 else str(era_year))
        elif kind == "elapsed":
            secs = (total or (v - _EPOCH)).total_seconds()
            unit = n[0]
            val = int(secs // 3600) if unit == "h" else int(secs // 60) if unit == "m" else int(secs)
            out.append(str(val).zfill(len(n)))
    return "".join(out)


def is_date_format(fmt: str | None) -> bool:
    """表示形式が日付・時刻用かどうか (セルへの日付入力を日付として扱うかの判定に使う)。"""
    fmt = _LOCALE_OVERRIDES.get(fmt or "General", fmt or "General")
    sec = _COLOR_RE.sub("", _split_sections(fmt)[0])
    return _is_date_section(_COND_RE.sub("", sec))
