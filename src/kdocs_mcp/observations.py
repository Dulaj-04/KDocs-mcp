"""Observation consistency: every number in the report must agree with the screenshots it came from, and
every worked calculation must add up.

The AI reads the screenshots (it can see images; this server cannot) and records each value it read as a
fact: {"name": "Annual energy", "value": "7,062", "unit": "kWh", "source": "sam-monthly-results.png"}.
check() then compares the report against those facts:

- a fact never used in the report (a reading left out);
- a sentence or table row that names a fact but gives a different number with the same unit (a stale or
  mistyped value, as when a simulation is re-run and one paragraph keeps the old result);
- a superseded value (from an earlier run) still appearing anywhere;
- a fact whose screenshot is missing from the assets folder, or never shown as a figure;
- numbers with units in the observation tables that match no fact (so they can be traced or flagged);
- display equations whose arithmetic does not give the result written after "=".

These are the mismatches found by hand in the wind power report (Weibull k against the Wind Atlas power
density, losses summed instead of combined, a rated speed read off the wrong point of the curve).
"""

from __future__ import annotations

import math
import re
from pathlib import Path

_NUM = r"[-−]?\d{1,3}(?:[,\u2009\u202f ]\d{3})+(?:\.\d+)?|[-−]?\d+(?:\.\d+)?"
_NUM_RX = re.compile(rf"(?<![\w.])({_NUM})(?![\d])")
_UNIT_AFTER = re.compile(r"^\s*(%|°|[A-Za-zµΩ°/²³·]+(?:/[A-Za-z²³]+)?)")
_NOT_UNITS = set("""to and or of at in on for the a an is are was were per from with by as than times x it its this that
these those month months year years day days hour hours turbine turbines module modules string strings panel panels
row rows page pages step steps figure table""".split())
IMAGE_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff")


def _to_float(text: str) -> float | None:
    t = str(text).strip().replace("−", "-").replace("{,}", "").replace(",", "").replace("\u2009", "").replace("\u202f", "")
    t = re.sub(r"(?<=\d) (?=\d{3}\b)", "", t)
    try:
        return float(t)
    except ValueError:
        return None


def _decimals(text: str) -> int:
    t = str(text).replace("{,}", "").replace(",", "")
    return len(t.split(".")[1]) if "." in t else 0


def _plain(markdown: str) -> str:
    """Markdown with maths turned into readable text ({,} -> ,  \\% -> %) and markup removed."""
    t = re.sub(r"```.*?```", " ", markdown, flags=re.S)
    t = t.replace("{,}", ",").replace("\\,", " ").replace("\\ ", " ").replace("\\%", "%")
    t = re.sub(r"\\text\{([^}]*)\}", r"\1", t)
    t = re.sub(r"!\[([^\]]*)\]\([^)]*\)(\{[^}]*\})?", r"\1", t)
    t = re.sub(r"\{#[^}]*\}", "", t)
    return t


def _norm_unit(u: str) -> str:
    u = (u or "").strip().lower().replace(" ", "").replace("²", "2").replace("³", "3").replace("·", "")
    return {"percent": "%", "deg": "°", "degrees": "°", "kwh/yr": "kwh/year", "mwh/yr": "mwh/year"}.get(u, u)


def _numbers_with_units(text: str) -> list[tuple[float, str, str]]:
    out = []
    for m in _NUM_RX.finditer(text):
        val = _to_float(m.group(1))
        if val is None:
            continue
        um = _UNIT_AFTER.match(text[m.end():])
        unit = _norm_unit(um.group(1)) if um else ""
        if unit in _NOT_UNITS or (len(unit) > 9 and "/" not in unit):
            unit = ""
        out.append((val, unit, m.group(1)))
    return out


def _same(a: float, b: float, shown: str = "") -> bool:
    tol = 0.5 * 10 ** -_decimals(shown) if shown else 0
    return abs(a - b) <= max(tol * 1.0001, abs(b) * 1e-9, 1e-12)


def _segments(markdown: str) -> list[tuple[int, str]]:
    """Sentences and table rows, with their line number, from the readable text."""
    segs = []
    for n, line in enumerate(_plain(markdown).splitlines(), 1):
        if not line.strip():
            continue
        if line.lstrip().startswith("|"):
            segs.append((n, line))
            continue
        for s in re.split(r"(?<=[.!?])\s+(?=[A-Z])", line):
            if s.strip():
                segs.append((n, s))
    return segs


def _section_lines(markdown: str, names: tuple[str, ...]) -> set[int]:
    lines, inside = set(), False
    for n, line in enumerate(markdown.splitlines(), 1):
        m = re.match(r"^#\s+(.*)$", line)
        if m:
            inside = any(k in m.group(1).lower() for k in names)
            continue
        if inside:
            lines.add(n)
    return lines


def check_facts(markdown: str, facts: list[dict], superseded: list | None = None, assets_dir: str | Path | None = None) -> list[dict]:
    issues: list[dict] = []

    def add(sev: str, where: str, msg: str, line: int = 0) -> None:
        issues.append({"severity": sev, "where": where, "message": msg, **({"line": line} if line else {})})

    segs = _segments(markdown)
    all_nums = [(n, v, u, raw) for n, s in segs for v, u, raw in _numbers_with_units(s)]
    fact_vals: dict[str, list[float]] = {}
    clean: list[dict] = []
    for f in facts or []:
        name = str(f.get("name", "")).strip()
        val = _to_float(f.get("value", ""))
        if not name or val is None:
            text_val = str(f.get("value", "")).strip()
            if name and text_val and text_val.lower() not in _plain(markdown).lower():
                add("error", name, f"'{text_val}' ({name}, from {f.get('source') or 'the observations'}) does not appear "
                    "in the report. Check the spelling against the screenshot.")
            continue
        unit = _norm_unit(f.get("unit", ""))
        fact_vals.setdefault(unit, []).append(val)
        clean.append({**f, "_name": name, "_val": val, "_unit": unit, "_shown": str(f.get("value"))})

    for f in clean:
        name, val, unit, shown = f["_name"], f["_val"], f["_unit"], f["_shown"]
        hits = [(n, raw) for n, v, u, raw in all_nums if _same(v, val, shown) and (not unit or not u or u == unit)]
        if not hits:
            add("warning", name, f"{name} = {shown} {f.get('unit', '')} (from {f.get('source') or 'the observations'}) is never "
                "given in the report. Add it to the observation tables or the text.")
        keys = [name] + [str(a) for a in f.get("aliases") or []]
        for n, s in segs:
            low = s.lower()
            if not any(k.lower() in low for k in keys if k):
                continue
            nums = _numbers_with_units(s)
            if any(_same(v, val, shown) for v, _, _ in nums):
                continue  # the right value is there (a sentence may also give other numbers)
            others = [raw for v, u, raw in nums if unit and u == unit and not any(_same(v, x) for x in fact_vals.get(unit, []))]
            if others:
                add("warning", name, f"Line {n} names '{name}' with {', '.join(others)} {f.get('unit', '')}, but the screenshot "
                    f"({f.get('source') or 'observations'}) gives {shown}. If it is a different quantity (a calculated value), "
                    f"leave it; otherwise correct it: \"{s.strip()[:120]}\"", n)
        src = str(f.get("source") or "").strip()
        if src and src.lower().endswith(IMAGE_EXT):
            if assets_dir and not (Path(assets_dir).expanduser() / src).is_file() and not Path(src).expanduser().is_file():
                add("warning", src, f"Screenshot '{src}' (source of {name}) is not in the assets folder.")
            if Path(src).name not in markdown:
                add("info", src, f"Screenshot '{Path(src).name}' (source of {name}) is not shown as a figure. Include it so the "
                    "value can be checked by the reader.")

    for old in superseded or []:
        item = old if isinstance(old, dict) else {"value": old}
        oval = _to_float(item.get("value", ""))
        if oval is None:
            continue
        ounit = _norm_unit(item.get("unit", ""))
        for n, v, u, raw in all_nums:
            if _same(v, oval, str(item.get("value"))) and (not ounit or u == ounit):
                add("error", str(item.get("name") or raw), f"Line {n} still has {raw} {u}, a value from an earlier run that has "
                    "been replaced. Update it and everything worked out from it.", n)

    obs_lines = _section_lines(markdown, ("observation", "result"))
    plain_lines = _plain(markdown).splitlines()
    untraced = []
    for n in sorted(obs_lines):
        line = plain_lines[n - 1] if n - 1 < len(plain_lines) else ""
        if not line.lstrip().startswith("|"):
            continue
        for v, u, raw in _numbers_with_units(line):
            if not u or u in ("x",):
                continue
            if not any(_same(v, x) or _same(v, x, raw) for x in fact_vals.get(u, [])):
                untraced.append(f"{raw} {u} (line {n})")
    if clean and untraced:
        add("info", "observation tables", "Values in the observation tables with no matching fact: " + ", ".join(untraced[:15])
            + (" ..." if len(untraced) > 15 else "") + ". Check each against its screenshot, or flag it as an estimate.")
    return issues


# --------------------------------------------------------------------------- worked calculations

def _latex_to_python(expr: str) -> str | None:
    e = expr
    e = re.sub(r"\\(?:text|mathrm|operatorname)\{[^}]*\}(?:\^\{?\d+\}?)?", " ", e)
    e = e.replace("{,}", "").replace("\\left", "").replace("\\right", "").replace("\\,", " ").replace("\\;", " ")
    e = e.replace("\\ ", " ").replace("\\!", "").replace("\\%", " ").replace("%", " ").replace("\\quad", " ")
    e = e.replace("\\times", "*").replace("\\cdot", "*").replace("×", "*").replace("−", "-").replace("\\div", "/")
    e = re.sub(r"\\pi\b", "(pi)", e)
    for _ in range(6):
        e2 = re.sub(r"\\[dt]?frac\{([^{}]*)\}\{([^{}]*)\}", r"((\1)/(\2))", e)
        e2 = re.sub(r"\\sqrt\{([^{}]*)\}", r"sqrt(\1)", e2)
        if e2 == e:
            break
        e = e2
    e = re.sub(r"\^\{([^{}]*)\}", r"**(\1)", e)
    e = re.sub(r"\^(\d+(?:\.\d+)?)", r"**\1", e)
    e = e.replace("{", "(").replace("}", ")").replace("[", "(").replace("]", ")")
    e = re.sub(r"(?<=\d),(?=\d{3}\b)", "", e)
    e = re.sub(r"(?<=\d) (?=\d{3}\b)", "", e)
    e = re.sub(r"°", " ", e)
    rest = re.sub(r"\b(?:pi|sqrt|exp|log|ln|sin|cos|tan)\b", "", e)
    if re.search(r"[A-Za-z\\_]", rest):
        return None  # still has symbols: not a numeric side
    e = re.sub(r"(?<=[\d)])\s*\(", "*(", e)  # 2(3) -> 2*(3)
    e = re.sub(r"\)\s*(?=[\d(])", ")*", e)
    e = e.replace("ln(", "log(")
    if not re.search(r"\d", e):
        return None
    return e.strip()


def _unit_of(side: str) -> str:
    m = re.search(r"\\(?:text|mathrm)\{\s*([^}]*)\}(\^\{?\d+\}?)?\s*$", side.strip())
    if m:
        return (m.group(1).strip() + re.sub(r"[^\d]", "", m.group(2) or "")).replace(" ", "")
    return "%" if re.search(r"\\?%\s*$", side.strip()) else ""


def _eval(expr: str) -> float | None:
    try:
        v = eval(expr, {"__builtins__": {}}, {"pi": math.pi, "sqrt": math.sqrt, "exp": math.exp, "log": math.log,
                                              "sin": math.sin, "cos": math.cos, "tan": math.tan})
        return float(v)
    except Exception:
        return None


def check_calculations(markdown: str, rel_tol: float = 0.006) -> list[dict]:
    """Recompute every display equation whose sides are plain numbers: '0.41 \\times 8760 = 3{,}592\\ \\text{kWh}'.
    Sides with symbols are skipped; sides with different units (W and kW) are treated as a conversion and skipped."""
    issues: list[dict] = []
    for m in re.finditer(r"\$\$(.+?)\$\$", markdown, flags=re.S):
        line = markdown.count("\n", 0, m.start()) + 1
        body = re.sub(r"\\(?:tag|label)\{[^}]*\}", "", m.group(1))
        for part in re.split(r"\\qquad|\\\\", body):
            sides = re.split(r"(?<![<>!])=|\\approx|≈", part)
            approx = [bool(re.search(r"\\approx|≈", part[:part.find(s)])) for s in sides]
            prev = None
            for i, side in enumerate(sides):
                py = _latex_to_python(side)
                val = _eval(py) if py else None
                cur = (val, _unit_of(side), side.strip(), i) if val is not None else None
                if prev and cur:
                    pv, pu, ps, _ = prev
                    cv, cu, cs, _ = cur
                    if {pu, cu} == {"%", ""}:  # 0.7816 = 78.16 %
                        pv = pv * 100 if cu == "%" and abs(pv) < 1.5 and abs(cv) >= 1.5 else pv
                        cv = cv * 100 if pu == "%" and abs(cv) < 1.5 and abs(pv) >= 1.5 else cv
                    if pu == cu or not pu or not cu:
                        shown = re.sub(r"\\(?:text|mathrm)\{[^}]*\}(?:\^\{?\d+\}?)?|\\[,% ]|\\ |%", "", cs).replace("{,}", "")
                        plain_num = re.fullmatch(r"\s*-?[\d.,]+\s*", shown or "")
                        tol = max(rel_tol * abs(cv), 0.5 * 10 ** -_decimals(shown.strip()) if plain_num else 0)
                        if approx[i]:
                            tol = max(tol, 0.02 * abs(cv))
                        if abs(pv - cv) > tol * 1.0001:
                            off = abs(pv - cv) / max(abs(cv), 1e-12) * 100
                            issues.append({
                                "severity": "error" if off > 2 else "warning", "where": f"equation at line {line}", "line": line,
                                "message": f"'{ps[:60]}' works out to {pv:.6g}, but the equation gives {cs[:40]} "
                                f"({off:.1f} % off). Recalculate it and every result that uses it."})
                prev = cur
    return issues


def check(markdown: str, facts: list[dict] | None = None, superseded: list | None = None,
          assets_dir: str | Path | None = None) -> dict:
    issues = check_facts(markdown, facts or [], superseded, assets_dir) if (facts or superseded) else []
    issues += check_calculations(markdown)
    order = {"error": 0, "warning": 1, "info": 2}
    issues.sort(key=lambda i: (order[i["severity"]], i.get("line", 0)))
    counts = {k: sum(1 for i in issues if i["severity"] == k) for k in order}
    return {"summary": {**{f"{k}s": v for k, v in counts.items()}, "facts_checked": len(facts or []),
                        "consistent": counts["error"] == 0}, "issues": issues}
