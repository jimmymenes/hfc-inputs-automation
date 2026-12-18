"""Form-derived rules for the HFC inputs populator.

Shared by app.py (Streamlit) and populate_hfc_inputs.py (CLI). Everything
here is read from the XLSForm itself, so it stays survey-agnostic:

  * derive_other_specify - pairs each select question with its "other,
    specify" text field using the text field's `relevance` (e.g.
    selected(${B1_1_livestock}, '-99')) instead of guessing from names.
    Falls back to the old name-suffix match when relevance gives nothing.
  * derive_logic         - builds logic-sheet rules from information the form
    already holds: cross-variable constraints (sum checks, "cannot exceed"
    checks, ID-match checks), fixed-length phone/ID regexes, and the
    "None" option in select_multiple lists.
"""
import io
import re

# Codes that conventionally mean "Other" in SurveyCTO choice lists.
OTHER_CODES = {"-99", "-96", "-77", "96", "97", "98", "99", "77"}

_OTHER_SUFFIXES = ("_oth", "_other", "_specify", "_oth_r", "_other_r", "_specify_r")


# ---------------------------------------------------------------- reading --

def _clean(s):
    return re.sub(r"<[^>]+>", "", str(s)).strip() if s else ""


def _norm_code(v):
    """Choice values come back as int/float/str; compare them as clean text."""
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def _first_col(col_idx, *prefixes):
    """Index of the first header equal to / starting with a prefix. Lets
    `label` match `label:English`, `constraint_message` match
    `constraint_message:English`, etc."""
    for p in prefixes:
        if p in col_idx:
            return col_idx[p]
    for p in prefixes:
        for k, i in col_idx.items():
            if k.startswith(p):
                return i
    return None


def parse_survey(source):
    """Read the survey + choices sheets.

    `source` is a file path or the raw bytes of an .xlsx.
    Returns (rows, choices):
      rows    - one dict per named row (including calculates), with repeat
                depth: name, type, base, list, label, relevance, constraint,
                message, required
      choices - {list_name: {value: label}}
    """
    from openpyxl import load_workbook
    handle = io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    wb = load_workbook(handle, read_only=True, data_only=True)

    ws = wb["survey"]
    it = ws.iter_rows(values_only=True)
    header = next(it, ()) or ()
    col_idx = {str(h).strip().lower(): i for i, h in enumerate(header) if h}
    c_type = _first_col(col_idx, "type")
    c_name = _first_col(col_idx, "name")
    c_label = _first_col(col_idx, "label")
    c_rel = _first_col(col_idx, "relevance")
    c_con = _first_col(col_idx, "constraint")
    c_msg = _first_col(col_idx, "constraint_message", "constraint message")
    c_req = _first_col(col_idx, "required")
    c_dis = _first_col(col_idx, "disabled")

    def get(row, i):
        return row[i] if i is not None and i < len(row) and row[i] is not None else None

    rows, depth = [], 0
    for row in it:
        t = str(get(row, c_type) or "").strip()
        n = str(get(row, c_name) or "").strip()
        dis = str(get(row, c_dis) or "").strip().lower() == "yes"
        tl = t.lower()
        if "begin" in tl and "repeat" in tl:
            if not dis:
                depth += 1
            continue
        if "end" in tl and "repeat" in tl:
            if not dis:
                depth = max(0, depth - 1)
            continue
        if dis or not n or not t:
            continue
        parts = t.split()
        rows.append({
            "name": n, "type": t, "base": parts[0].lower(),
            "list": parts[1] if len(parts) > 1 else None,
            "label": _clean(get(row, c_label)),
            "relevance": str(get(row, c_rel) or ""),
            "constraint": str(get(row, c_con) or ""),
            "message": _clean(get(row, c_msg)),
            "required": str(get(row, c_req) or "").strip().lower() == "yes",
            "in_repeat": depth > 0, "nested_repeat": depth > 1,
        })

    choices = {}
    if "choices" in wb.sheetnames:
        cit = wb["choices"].iter_rows(values_only=True)
        ch = next(cit, ()) or ()
        ci = {str(h).strip().lower(): i for i, h in enumerate(ch) if h}
        c_list = _first_col(ci, "list name", "list_name")
        c_val = _first_col(ci, "name", "value")
        c_lab = _first_col(ci, "label")
        for row in cit:
            ln, val = get(row, c_list), get(row, c_val)
            if ln is None or val is None:
                continue
            choices.setdefault(str(ln).strip(), {})[_norm_code(val)] = _clean(get(row, c_lab))
    wb.close()
    return rows, choices


def fmt_name(v):
    """Stata wildcard for repeat-group variables (same rule as the app)."""
    name = str(v["name"]).strip()
    if v.get("nested_repeat"):
        return f"{name}??"
    if v.get("in_repeat"):
        return f"{name}*"
    return name


# ---------------------------------------------------------- other specify --

_REL_PATTERNS = (
    # selected(${parent}, '-99')
    re.compile(r"selected\(\s*\$\{(\w+)\}\s*,\s*['\"]?(-?\d+)['\"]?\s*\)"),
    # ${parent} = -99   /   ${parent}='-99'
    re.compile(r"\$\{(\w+)\}\s*=\s*['\"]?(-?\d+)['\"]?"),
)


def derive_other_specify(rows, choices):
    """Return [(parent_var, child_var, other_code)] for every select question
    that has an 'other, specify' text field.

    1. Relevance match: a text field whose relevance tests a select question
       against its "other" code. Catches children that are not named
       <parent>_oth (e.g. B1_1_oth for parent B1_1_livestock).
    2. Name match: <parent> + _oth / _other / _specify ... as before.
    """
    selects = {r["name"]: r for r in rows if r["base"] in ("select_one", "select_multiple")}
    texts = [r for r in rows if r["base"] == "text"]
    pairs, used_parents, used_children = [], set(), set()

    def is_other_code(parent, code):
        label = choices.get(parent["list"] or "", {}).get(code, "")
        return code in OTHER_CODES or bool(re.search(r"\bother\b", label, re.I))

    for t in texts:
        for pat in _REL_PATTERNS:
            hit = None
            for m in pat.finditer(t["relevance"]):
                p = selects.get(m.group(1))
                if p and is_other_code(p, m.group(2)):
                    hit = (p, m.group(2))
                    break
            if hit:
                p, code = hit
                if p["name"] not in used_parents:
                    pairs.append((p, t, code))
                    used_parents.add(p["name"])
                    used_children.add(t["name"])
                break

    text_by_name = {t["name"]: t for t in texts}
    for p in selects.values():
        if p["name"] in used_parents:
            continue
        for suf in _OTHER_SUFFIXES:
            c = text_by_name.get(p["name"] + suf)
            if c and c["name"] not in used_children:
                pairs.append((p, c, "-99"))
                used_parents.add(p["name"])
                used_children.add(c["name"])
                break

    order = {r["name"]: i for i, r in enumerate(rows)}
    pairs.sort(key=lambda x: order[x[0]["name"]])
    return pairs


# ------------------------------------------------------------------ logic --

_VAR = re.compile(r"\$\{(\w+)\}")
_UNSUPPORTED = re.compile(r"if\s*\(|pulldata|jr:|once\s*\(|coalesce|string-length|regex\s*\(|selected\s*\(|count-selected|\bdate\b|today\(|now\(", re.I)


def _split_top(expr, op):
    parts, depth, last, i = [], 0, 0, 0
    pat = re.compile(r"\s" + op + r"\s", re.I)
    while i < len(expr):
        c = expr[i]
        if c == "(":
            depth += 1
        elif c == ")":
            depth -= 1
        elif depth == 0:
            m = pat.match(expr, i)
            if m:
                parts.append(expr[last:i].strip())
                last = i = m.end()
                continue
        i += 1
    parts.append(expr[last:].strip())
    return [p for p in parts if p]


def _to_stata(clause, var, calcs=frozenset()):
    """XLSForm expression -> Stata expression.

    `calcs` = names of calculate fields. SurveyCTO's Stata export leaves
    calculate fields as text, so comparing one with a numeric variable gives
    r(109) type mismatch; wrap them in real() so they compare as numbers."""
    e = _VAR.sub(lambda m: f"real({m.group(1)})" if m.group(1) in calcs else m.group(1), clause)
    e = re.sub(r"(?<![\w.])\.(?![\w.])", var, e)          # "." = this field
    e = re.sub(r"(?<![<>!=])=(?!=)", "==", e)               # = -> ==
    e = re.sub(r"\s+and\s+", " & ", e, flags=re.I)
    e = re.sub(r"\s+or\s+", " | ", e, flags=re.I)
    e = re.sub(r"'(-?\d+(?:\.\d+)?)'", r"\1", e)            # '-999' -> -999
    e = re.sub(r"\s+", " ", e).strip()
    return e


def derive_logic(rows, choices):
    """Return (rules, skipped).

    rules   - list of dicts: variable, label, assert_, if_condition, notes
    skipped - list of (variable, reason) the user should review by hand
    """
    by_name = {r["name"]: r for r in rows}
    calcs = {r["name"] for r in rows if r["base"] == "calculate"}
    rules, skipped = [], []

    # 1. Constraints that reference other fields, and fixed-length regexes.
    for r in rows:
        c = r["constraint"].strip()
        if not c:
            continue
        name = r["name"]

        # Fixed-length digit fields, e.g. regex(., '^[0-9]{10}$') [or .='-999']
        m = re.search(r"regex\(\s*\.\s*,\s*'\^\[0-9\]\{(\d+)\}\$'\s*\)", c)
        if m and "${" not in c:
            if r["in_repeat"]:
                skipped.append((name, "length check inside a repeat group"))
                continue
            n = m.group(1)
            expr = f"strlen({name})=={n}"
            extra = re.findall(r"\.\s*=\s*'?(-?\d+)'?", c)
            # No double quotes in the output: the Stata DMS do-file wraps the
            # assert text in quotes, so a quote inside it ends the string early
            # (r(198) invalid name). real() turns the text code into a number.
            for code in extra:
                expr += f" | real({name})=={code}"
            if r["relevance"] or not r["required"]:
                expr += f" | missing({name})"
            rules.append({"variable": name, "label": r["message"] or f"{r['label']} has {n} digits",
                          "assert_": expr, "if_condition": None,
                          "notes": "from regex constraint"})
            continue

        if "${" not in c:
            continue
        if _UNSUPPORTED.search(c):
            skipped.append((name, "constraint uses a function the tool cannot translate"))
            continue

        refs = _VAR.findall(c)
        unknown = [x for x in refs if x not in by_name]
        if unknown:
            skipped.append((name, f"references unknown field(s): {', '.join(unknown)}"))
            continue
        if r["in_repeat"] or any(by_name[x]["in_repeat"] for x in refs):
            skipped.append((name, "constraint involves a repeat-group variable"))
            continue

        # Keep only the top-level clauses that mention another field; the
        # pure bounds (.>=0 and .<=100) already belong to the constraints sheet.
        and_parts = _split_top(c, "and")
        kept = [p for p in and_parts if "${" in p]
        if not kept:
            continue
        expr = " & ".join(_to_stata(p, name, calcs) for p in kept)
        uses_calc = any(x in calcs for x in refs)
        is_num = r["base"] in ("integer", "decimal")
        rules.append({"variable": name,
                      "label": r["message"] or r["label"],
                      "assert_": expr,
                      "if_condition": f"!missing({name})" if is_num else None,
                      "notes": ("from form constraint; calculate field wrapped in real() - "
                                "remove real() if Stata says the variable is already numeric")
                               if uses_calc else "from form constraint"})

    # 2. "None" option must not be combined with other options.
    for r in rows:
        if r["base"] != "select_multiple" or not r["list"]:
            continue
        opts = choices.get(r["list"], {})
        none_codes = [v for v, lab in opts.items()
                      if re.match(r"^\s*(none|no one|nothing)\b", lab, re.I) and re.fullmatch(r"-?\d+", v)]
        if not none_codes:
            continue
        if r["in_repeat"]:
            skipped.append((r["name"], "'None' check inside a repeat group"))
            continue
        code = none_codes[0]
        dummy = f"{r['name']}_{code}" if not code.startswith("-") else f"{r['name']}_n{code[1:]}"
        rules.append({"variable": r["name"],
                      "label": "None not combined with other options",
                      "assert_": f"real({r['name']})=={code}",
                      "if_condition": f"{dummy}==1",
                      "notes": "from choice list"})
    return rules, skipped


# -------------------------------------------------------- keep variables --

_HHID_PATTERNS = (
    r"^(\w*_)?(hhid|hh_id|household_id|householdid)$",
    r"^(\w*_)?(respondent|resp|farmer|member|participant)_?id$",
    r"^(\w*_)?id$",
)
_LOCATION = re.compile(r"(region|district|woreda|zone|kebele|ward|village|community|county|cluster|ketena)", re.I)
_STAFF = (
    re.compile(r"^(\w*_)?supervisor(_id)?$", re.I),
    re.compile(r"^(\w*_)?(enumerator|enum|surveyor|interviewer)(_id)?$", re.I),
)


def detect_keep_vars(rows, max_locations=2):
    """Suggest the identifying variables for the `keep` column, in this order:
    household/respondent ID, up to `max_locations` location fields, then the
    supervisor and enumerator fields. Only top-level (non-repeat) questions
    are considered. Returns a space-separated string for Stata, or ''."""
    top = [r for r in rows if not r["in_repeat"] and r["base"] != "calculate"
           and r["base"] not in ("note", "start", "end", "deviceid")]
    keep = []

    for pat in _HHID_PATTERNS:
        hit = next((r for r in top if re.match(pat, r["name"], re.I)
                    and r["base"] in ("text", "integer", "decimal", "select_one")), None)
        if hit:
            keep.append(hit["name"])
            break

    locs = [r["name"] for r in top if r["base"] == "select_one" and _LOCATION.search(r["name"])]
    keep += locs[:max_locations]

    for pat in _STAFF:
        hit = next((r for r in top if re.match(pat, r["name"])
                    and r["base"] in ("select_one", "text", "integer")), None)
        if hit and hit["name"] not in keep:
            keep.append(hit["name"])
    return " ".join(keep)
