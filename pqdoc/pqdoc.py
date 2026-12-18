#!/usr/bin/env python3
"""
pqdoc — Power BI Dataflow (Gen1 / Power Query) export JSON documentation tool.

Reads one or more dataflow export JSON files (exported from Power BI /
Fabric dataflows) and produces a per-dataflow Markdown document covering:

  1. Parameters              — every PQ parameter query (IsParameterQuery),
                               with type, value and which queries use it
  2. ALL data sources        — connector + connection string / upstream
                               dataflow entity, and which queries use them
  3. Transformation steps    — every step, named, in order, with the PQ
                               function each one calls
  4. Output tables           — entities with columns (name + type),
                               refresh location and load status
  5. Lineage                 — each output table traced back to its
                               ultimate source(s)

Usage:
  python3 pqdoc.py file1.json [file2.json ...] [-o outdir] [--redact] [--name NAME]
  python3 pqdoc.py serve [--host HOST] [--port PORT]

Inputs may be dataflow export JSON or raw Power Query M text (paste mode):
JSON is detected per file by content, not extension.
"""

import argparse
import json
import os
import re
import sys
from collections import OrderedDict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

# ---------------------------------------------------------------------------
# Connector / source detection
# ---------------------------------------------------------------------------
_CONNECTORS = [
    ("SharePoint.Files",    re.compile(r'SharePoint\.Files\(\s*"[^"]*"')),
    ("SharePoint.Tables",   re.compile(r'SharePoint\.Tables\(\s*"[^"]*"')),
    ("SharePoint.List",     re.compile(r'SharePoint\.List\(\s*"[^"]*"')),
    ("Web.Contents",        re.compile(r'Web\.Contents\(\s*"[^"]*"')),
    ("Web.Page",            re.compile(r'Web\.Page\(\s*"[^"]*"')),
    ("Excel.OnDataRange",   re.compile(r'Excel\.OnDataRange\(\s*"[^"]*"')),
    ("Excel.Workbook",      re.compile(r'\bExcel\.Workbook\b')),
    ("OData.Feed",          re.compile(r'OData\.Feed\(\s*"[^"]*"')),
    ("Sql.Database",        re.compile(r'Sql\.Database\(\s*"[^"]*"\s*,\s*"[^"]*"')),
    ("AzureSql.Database",   re.compile(r'AzureSql\.Database\(\s*"[^"]*"\s*,\s*"[^"]*"')),
    ("PostgreSQL.Database", re.compile(r'PostgreSQL\.Database\(\s*"[^"]*"')),
    ("MySQL.Database",      re.compile(r'MySql\.Database\(\s*"[^"]*"')),
    ("Oracle.Database",     re.compile(r'Oracle\.Database\(\s*"[^"]*"')),
    ("Odbc",                re.compile(r'Odbc\(\s*"[^"]*"')),
    ("Csv.Document",        re.compile(r'\bCsv\.Document\b')),
    ("Json.Document",       re.compile(r'\bJson\.Document\b')),
    ("Xml.Document",        re.compile(r'\bXml\.Document\b')),
    ("Parquet.Document",    re.compile(r'Parquet\.Document\b')),
    ("GoogleSheets",        re.compile(r'GoogleSheets\b')),
    ("Kusto",               re.compile(r'Kusto\.FromCluster\(\s*"[^"]*"')),
    ("PowerBI.Dataflow",    re.compile(r'PowerBI\.\w+\b')),
    ("PowerPlatform.Dataflows", re.compile(r'PowerPlatform\.Dataflows\b')),
    ("AzureBlob",           re.compile(r'AzureBlob\.\w+\(\s*"')),
    ("OneDrive",            re.compile(r'OneDrive\.Folders?\(\s*"')),
    ("Folder",              re.compile(r'\bFolder\.\w+\(\s*"')),
    ("File.Contents",       re.compile(r'File\.Contents\(\s*"[^"]*"')),
]

# document-of-binary: read [Content] from an upstream query, not a direct conn
_INLINE_DOCS = {"Csv.Document", "Json.Document", "Xml.Document",
                "Excel.Workbook", "Parquet.Document"}


def find_connectors(expr):
    """Return list of (connector_label, connection_string_or_None) found in expr."""
    found = []
    for label, rx in _CONNECTORS:
        m = rx.search(expr)
        if m:
            q = re.search(r'"([^"]*)"', m.group(0))
            found.append((label, q.group(1) if q and q.lastindex else None))
    return found


def referenced_queries(expr, known_names):
    """Identify other local shared queries referenced inside an expression.
    Matches bare references (Name) and quoted/escaped ones (#"Name")."""
    refs = set()
    for name in known_names:
        esc = re.escape(name)
        if (re.search(r'(?<![\w."])' + esc + r'(?![\w])', expr)
                or re.search(r'#"' + esc + r'"', expr)):
            refs.add(name)
    return refs

# identifiers that should not be mistaken for upstream dataflow entities
_PQ_BUILTINS = {
    "Table", "Text", "List", "Excel", "SharePoint", "Json", "Csv", "Xml", "Web",
    "Type", "Date", "DateTime", "Duration", "Number", "Binary", "Time", "Record",
    "Value", "Function", "Section", "Int64", "Int32", "Int16", "Int8", "Splitter",
    "JoinKind", "QuoteStyle", "Replacer", "ValueFieldType", "Order", "TableShape",
    "null", "each", "in", "let", "type", "meta", "as", "if", "then", "else",
    "for", "and", "or", "true", "false", "null", "Source", "Error", "ExtraValues",
    "Value", "Binary", "Records", "Columns", "Data", "Item", "Content",
}


def first_function(expr):
    """Best-effort: the PQ function a step's expression primarily calls."""
    expr = expr.strip()
    m = re.match(r'(?:#\w+|[\w.]+)\s*\(', expr)
    if m:
        return m.group(0).rstrip("(").strip()
    m = re.search(r'=\s*(?:each\s+)?#"?([\w.]+)\s*\(', expr)
    if m:
        return m.group(1)
    return ""


_META_RX = re.compile(r'meta\s*\[(.*?)\]', re.S)


def parse_meta_pairs(expr):
    """Parse 'meta [K = v, K = v, ...]' attribute pairs from an M expression."""
    out = {}
    for content in _META_RX.findall(expr):
        for k, v in re.findall(r'([A-Za-z_]\w*)\s*=\s*([^,\[\]]+)', content):
            out.setdefault(k.strip(), v.strip())
    return out


# ---------------------------------------------------------------------------
# Lint: flag inefficient step patterns (text heuristics on step expressions)
# ---------------------------------------------------------------------------
_LINT_DOC = {
    "PQ-O2N2": ("correlated per-row table scan — a row lambda scans or filters the whole "
                "table for every row (O(rows^2)). Rewrite as one Table.Group pass, then join "
                "the results back on the key."),
    "PQ-N1": ("per-row call into another query/source from inside a row lambda — N+1 source "
              "round-trips, one per row. Hoist the call out of the lambda, or load both sides "
              "and merge."),
    "PQ-RC": ("Table.RowCount(Table.SelectRows(...)) used as an existence test — use "
              "Table.IsEmpty(...) so evaluation stops at the first match."),
    "PQ-ROWPARSE": ("row-by-row parse/convert inside a row lambda — move to column-level "
                    "Table.TransformColumns where possible."),
}
_ROW_PARSE_RX = re.compile(
    r'\b(Date\.FromText|DateTime\.FromText|Date\.From|Number\.From|Json\.Document'
    r'|Text\.Range|Text\.Middle)\s*\(')
_LAMBDA_RX = re.compile(r'\(\s*([A-Za-z_]\w*)\s*(?:,[^()]*)?\)\s*=>')
_TABLE_SCAN_RX = re.compile(r'\bTable\.(SelectRows|RowCount|Max|Min|Sort|Group|RemoveRows)\s*\(')


# ---------------------------------------------------------------------------
# Opt-in redaction (--redact): mask secret-like values for shareable docs
# ---------------------------------------------------------------------------
_REDACT_KW_RX = re.compile(
    r'(?i)(client[_\s-]?id|client[_\s-]?secret|secret|token|password|pwd|credential'
    r'|accountkey|sharedaccesssignature|api[_\s-]?key|tenant)')
_REDACT_CRED_RX = re.compile(
    r'(?i)\b(client[_\s-]?id|client[_\s-]?secret|secret|password|pwd|token'
    r'|api[_\s-]?key|accountkey|sharedaccesssignature|sig)(\s*=\s*)[^;"\',\s)]+')
_REDACT_LONG_RX = re.compile(r'(?<![A-Za-z0-9+/])[A-Za-z0-9+/]{40,}={0,2}')
# Bare GUID-shaped parameter values (tenant/client GUIDs) are sensitive identifiers
_GUID_VALUE_RX = re.compile(
    r'^\s*"?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}"?\s*$')


def _scrub_secrets(text):
    if not isinstance(text, str):
        return text
    text = _REDACT_CRED_RX.sub(lambda m: m.group(1) + m.group(2) + '«redacted»', text)
    return _REDACT_LONG_RX.sub('«redacted»', text)


def apply_redaction(r):
    """Mask secret-like values in-place: secret-named params wholesale, GUID-shaped
    param values wholesale, credential assignments and long opaque tokens elsewhere."""
    for p in r["params"]:
        if _REDACT_KW_RX.search(p.get("name") or "") or _GUID_VALUE_RX.match(str(p.get("value") or "")):
            p["value"] = "«redacted»"
        else:
            p["value"] = _scrub_secrets(p["value"])
    for key in list(r["sources"]):
        r["sources"][key]["detail"] = _scrub_secrets(r["sources"][key]["detail"])

    def scrub_obj(o):
        if isinstance(o, dict):
            return {k: scrub_obj(v) for k, v in o.items()}
        if isinstance(o, list):
            return [scrub_obj(v) for v in o]
        return _scrub_secrets(o)

    r["conn_overrides"] = scrub_obj(r["conn_overrides"])


def _call_region(expr, start):
    """Text of the call expression starting at the '(' at expr[start], balanced."""
    depth, i, n = 0, start, len(expr)
    while i < n:
        c = expr[i]
        if c == '(':
            depth += 1
        elif c == ')':
            depth -= 1
            if depth == 0:
                return expr[start:i + 1]
        elif c == '"':
            i += 1
            while i < n and expr[i] != '"':
                if expr[i] == '\\':
                    i += 1
                i += 1
        i += 1
    return expr[start:]


def lint_expression(expr, known_names):
    """Return sorted lint codes flagged for one step expression."""
    codes = set()
    params = [m.group(1) for m in _LAMBDA_RX.finditer(expr)]
    for m in _TABLE_SCAN_RX.finditer(expr):
        region = _call_region(expr, m.end() - 1)
        fname = m.group(1)
        if fname in ("SelectRows", "RemoveRows", "Sort") and params:
            if any(re.search(r'\b' + re.escape(p) + r'\s*\[', region) for p in params):
                codes.add("PQ-O2N2")
        if fname == "RowCount" and re.search(r'\bTable\.SelectRows\s*\(', region):
            codes.add("PQ-RC")
    for m in _LAMBDA_RX.finditer(expr):
        body = expr[m.end():]
        for name in known_names:
            if name != m.group(1) and re.search(
                    r'(?<![\w."])' + re.escape(name) + r'\s*[([]', body):
                codes.add("PQ-N1")
                break
        if _ROW_PARSE_RX.search(body):
            codes.add("PQ-ROWPARSE")
    return sorted(codes)

# ---------------------------------------------------------------------------
# Query model
# ---------------------------------------------------------------------------
class Query:
    def __init__(self, name):
        self.name = name
        self.steps = []          # [(step_name, expression)]
        self.expr = ""           # full let..in body
        self.is_parameter = False
        self.param_meta = {}     # meta [...] pairs, if this is a parameter query
        self.param_value = ""    # expression before the meta block

    @property
    def source_step(self):
        for nm, ex in self.steps:
            if nm.lower() == "source":
                return ex
        return self.steps[0][1] if self.steps else ""


_STEP_NAME_RX = re.compile(r'^\s*(?:#?"([^"]+)"|#?([A-Za-z_][\w ]*))\s*=\s*(.*)$')


def parse_document(doc):
    queries = OrderedDict()
    # shared declarations come in three shapes:
    #   shared Name = let ...            (plain query)
    #   shared #"Name" = let ...          (quoted/escaped name)
    #   shared #"Name" = (x as t) => let ...   (parameterised function)
    headers = list(re.finditer(
        r'(?m)^\s*shared\s+(#?"([^"\n]+)"|([A-Za-z_][\w]*))\s*=',
        doc))
    for i, h in enumerate(headers):
        name = (h.group(2) or h.group(3)).strip()
        start = h.end()
        end = headers[i + 1].start() if i + 1 < len(headers) else len(doc)
        body = doc[start:end]

        q = Query(name)
        if "IsParameterQuery" in body:
            q.is_parameter = True

        in_match = None
        for m in re.finditer(r'\r?\n[ \t]*\bin\b(?![\w])', body):
            in_match = m
        steps_region = body[:in_match.start()] if in_match else body

        for line in steps_region.splitlines():
            stripped = line.strip()
            if not stripped or stripped.startswith("//"):
                continue
            m = _STEP_NAME_RX.match(line)
            if m:
                sname = (m.group(1) or m.group(2)).strip()
                q.steps.append((sname, m.group(3).strip().rstrip(",").strip()))
            elif q.steps:
                nm, ex = q.steps[-1]
                q.steps[-1] = (nm, ex.rstrip(",") + " " + stripped.rstrip(","))
        q.expr = body.strip()
        if q.is_parameter:
            for _sn, _se in q.steps:
                if "IsParameterQuery" in _se:
                    q.param_meta = parse_meta_pairs(_se)
                    q.param_value = re.split(r'\s*meta\s*\[', _se, maxsplit=1)[0].strip()
                    break
            if not q.param_meta:
                # Literal-value parameter declaration: `shared p = <value> meta [...];`
                # has no steps — take meta/value from the first declaration line.
                for line in body.splitlines():
                    s = line.strip()
                    if not s or s.startswith("//"):
                        continue
                    q.param_meta = parse_meta_pairs(s)
                    q.param_value = re.split(r'\s*meta\s*\[', s, maxsplit=1)[0].strip()
                    break
        queries[name] = q
    return queries

# ---------------------------------------------------------------------------
# Source classification & lineage
# ---------------------------------------------------------------------------
def dep_graph(all_queries):
    """{query_name: set(local names it references anywhere)}"""
    g = {}
    for name, q in all_queries.items():
        others = set(all_queries) - {name}
        g[name] = referenced_queries(q.expr, others)
    return g


def leaves_of(start_name, g, all_queries):
    """Walk the dependency graph DOWN to leaves.
    Returns (local_leaf_list, external_entity_names)."""
    local = set(all_queries)
    leaves, exts, seen = [], set(), set()
    stack = [start_name]
    while stack:
        cur = stack.pop()
        if cur in seen:
            continue
        seen.add(cur)
        q = all_queries.get(cur)
        if q is None:
            exts.add(cur)
            continue
        deps = g.get(cur, set())
        if not deps:
            if getattr(q, "is_parameter", False):
                leaves.append(("parameter", f"sample file — {cur}"))
            else:
                conns = find_connectors(q.source_step)
                if conns:
                    label, cs = conns[0]
                    if label in _INLINE_DOCS:
                        leaves.append(("embedded-binary", f"[Content] binary — {cur}"))
                    elif label == "PowerPlatform.Dataflows":
                        me = re.search(r'\[entity\s*=\s*"([^"]+)"', q.expr)
                        mi = re.search(r'\[dataflowId\s*=\s*"([^"]+)"', q.expr)
                        ent = me.group(1) if me else "?"
                        leaves.append(("upstream-dataflow", f"{ent} (dataflow {mi.group(1)[:8] if mi else '?'}…)" ))
                    else:
                        leaves.append((label, cs or "n/a"))
                else:
                    exts.add(cur)
            continue
        stack.extend(d for d in deps if d not in seen)
    return leaves, exts


def classify_source(query, all_queries, upstream):
    """(kind, detail) for the query's source step."""
    if getattr(query, "is_parameter", False):
        return "parameter", "binary/parameter sample"
    src = query.source_step
    conns = find_connectors(src)
    if conns:
        label, cs = conns[0]
        if label in _INLINE_DOCS:
            return "embedded-binary", "document of [Content] from upstream query"
        if label == "PowerPlatform.Dataflows":
            m_ent = re.search(r'\[entity\s*=\s*"([^"]+)"', query.expr)
            m_id = re.search(r'\[dataflowId\s*=\s*"([^"]+)"', query.expr)
            ent = m_ent.group(1) if m_ent else "?"
            df = m_id.group(1) if m_id else "?"
            return "upstream-dataflow", f"{ent}  (dataflow {df[:8]}…)"
        return label, cs or "n/a"
    refs = referenced_queries(src, set(all_queries) - {query.name})
    if refs:
        return "shared-query", ", ".join(sorted(refs))
    # otherwise: bare identifier = upstream dataflow entity (or external ref)
    ext = None
    for m in re.finditer(r'(?<![\w."])([A-Za-z_][\w]*)(?![\w(])', src):
        tok = m.group(1)
        if tok in _PQ_BUILTINS or tok in all_queries:
            continue
        ext = tok
        break
    if ext:
        return ("upstream-dataflow" if upstream else "external-entity"), ext
    return "unknown", None

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def slugify(name):
    return re.sub(r'[^A-Za-z0-9]+', '-', name).strip('-').lower()


def _query_name_token(name):
    """A pasted query name in the form it must take inside a shared
    declaration: bare when it is a plain identifier, else #"quoted"."""
    name = (name or "").strip()
    if not name:
        return "PastedQuery"
    if re.fullmatch(r"[A-Za-z_][\w]*", name):
        return name
    return '#"' + name.replace('"', "") + '"'


def _split_input(text):
    """Per-file detection: a parsed object carrying 'pbi:mashup' is a dataflow
    export; anything else is raw M text."""
    try:
        d = json.loads(text)
    except ValueError:
        return None
    return d if isinstance(d, dict) and "pbi:mashup" in d else None


def _report_from_export(d, file_label):
    mashup = d.get("pbi:mashup", {})
    return _assemble(
        name=d.get("name", os.path.basename(file_label)),
        description=d.get("description", ""),
        modified=d.get("modifiedTime", ""),
        outfmt=d.get("ppdf:outputFileFormat", "n/a"),
        file_label=file_label,
        doc=mashup.get("document", ""),
        qmeta=mashup.get("queriesMetadata", {}),
        conn_overrides=mashup.get("connectionOverrides", []),
        entities=d.get("entities", []))


def _report_from_m_text(text, name=None, file_label="(pasted)"):
    """Raw M text (paste mode): shared declarations parse directly; a bare
    single query (let ... in ..., no shared headers) is wrapped into one
    synthesised shared query. CRLF-safe for Windows pastes."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    stem = os.path.splitext(os.path.basename(file_label))[0]
    if not re.fullmatch(r"[A-Za-z_][\w]*", stem or ""):
        stem = ""  # label like "(pasted)" is not a usable query name
    if text.strip() and not parse_document(text):
        text = "shared {} = {}".format(
            _query_name_token((name or "").strip() or stem), text.strip())
    title = (name or "").strip() or stem or "Pasted document"
    return _assemble(
        name=title or file_label, description="", modified="", outfmt="n/a",
        file_label=file_label, doc=text, qmeta={},
        conn_overrides=[], entities=[])


def build_report(path, name=None):
    """Document one input file — dataflow export JSON or pasted M text.
    `name` hints the title for M-text input; ignored for JSON exports."""
    with open(path, encoding="utf-8") as f:
        text = f.read()
    d = _split_input(text)
    if d is not None:
        return _report_from_export(d, path)
    return _report_from_m_text(text, name=name, file_label=path)


def build_report_from_text(text, name=None, file_label="(pasted)"):
    """Same pipeline as build_report(), fed text instead of a path."""
    d = _split_input(text)
    if d is not None:
        return _report_from_export(d, file_label)
    return _report_from_m_text(text, name=name, file_label=file_label)


def _assemble(name, description, modified, outfmt, file_label, doc,
              qmeta, conn_overrides, entities):
    """Shared report pipeline — both input paths end up here, so export JSON
    and pasted M text produce one report shape."""
    queries = parse_document(doc)
    g = dep_graph(queries)
    upstream = any("PowerPlatformDataflows" in json.dumps(c) for c in conn_overrides)

    # --- sources (deduped by connector+connection or entity) ---
    sources = OrderedDict()
    query_sources = OrderedDict()
    for qname in queries:
        kind, detail = classify_source(queries[qname], queries, upstream)
        if kind in ("shared-query", "unknown"):
            continue
        key = (kind, detail or "n/a")
        sources.setdefault(key, {"kind": kind, "detail": detail or "n/a", "queries": []})
        sources[key]["queries"].append(qname)
        query_sources[qname] = (kind, detail)

    # --- steps ---
    steps_report = OrderedDict()
    for qname, q in queries.items():
        steps_report[qname] = {
            "steps": [{"name": s[0], "fn": first_function(s[1]),
                       "flags": lint_expression(s[1], set(queries))} for s in q.steps],
            "load_enabled": qmeta.get(qname, {}).get("loadEnabled"),
            "source": query_sources.get(qname),
        }

    # --- outputs ---
    outputs = []
    for e in entities:
        outputs.append({
            "name": e.get("name"),
            "description": e.get("description", ""),
            "columns": [(a.get("name"), a.get("dataType", "")) for a in e.get("attributes", [])],
            "refresh_location": e.get("pbi:refreshPolicy", {}).get("location", ""),
        })

    # --- parameters (PQ parameter queries: meta [IsParameterQuery = true]) ---
    params = []
    for qname, q in queries.items():
        if not q.is_parameter:
            continue
        meta = q.param_meta
        ptype = re.sub(r'^\s*type\s+', '', meta.get("Type", "")).strip() or "n/a"
        required = {"true": "yes", "false": "no"}.get(
            meta.get("IsParameterQueryRequired", "").lower(), "—")
        val = q.param_value or "—"
        if len(val) > 160:
            val = val[:157] + "…"
        used_by = sorted(n for n, q2 in queries.items()
                         if n != qname and referenced_queries(q2.expr, {qname}))
        params.append({"name": qname, "type": ptype, "required": required,
                       "value": val, "used_by": used_by})

    # --- lineage: output -> leaves ---
    out_lineage = {}
    for o in outputs:
        oname = o["name"]
        if oname in queries:
            leaves, exts = leaves_of(oname, g, queries)
        else:
            q = queries.get(oname)
            leaves = []
            exts = set()
        out_lineage[oname] = {"leaves": sorted(leaves), "exts": sorted(exts)}

    lint = {}
    for info in steps_report.values():
        for s in info["steps"]:
            for c in s["flags"]:
                lint[c] = lint.get(c, 0) + 1

    return {
        "lint": dict(sorted(lint.items())),
        "file": file_label,
        "name": name,
        "description": description,
        "modified": modified,
        "outfmt": outfmt,
        "sources": sources,
        "steps_report": steps_report,
        "outputs": outputs,
        "params": params,
        "out_lineage": out_lineage,
        "conn_overrides": conn_overrides,
        "query_count": len(queries),
        "upstream": upstream,
    }


def render_markdown(r):
    L = []
    L.append(f"# {r['name']}")
    L.append("")
    if r["description"]:
        L.append(f"> {r['description']}")
        L.append("")
    L.append(f"- **File:** `{r['file']}`")
    if r["modified"]:
        L.append(f"- **Modified:** {r['modified']}")
    L.append(f"- **Shared queries:** {r['query_count']}")
    L.append(f"- **Parameters:** {len(r['params'])}")
    if r["lint"]:
        L.append("- **Lint:** " + ", ".join(f"`{c}` ×{n}" for c, n in r["lint"].items()))
    else:
        L.append("- **Lint:** clean — no inefficient step patterns flagged")
    if r["upstream"]:
        L.append("- **Consumes upstream dataflows** (PowerPlatformDataflows connection)")
    L.append("")

    # parameters
    L.append("## 1. Parameters")
    L.append("")
    if not r["params"]:
        L.append("_No parameters — this dataflow declares no parameter queries._")
        L.append("")
    else:
        L.append("| Parameter | Type | Required | Value / source | Used by |")
        L.append("|-----------|------|----------|----------------|---------|")
        for p in r["params"]:
            ub = ", ".join(f"`{q}`" for q in p["used_by"]) or "—"
            L.append(f"| `{p['name']}` | {p['type']} | {p['required']} | `{p['value']}` | {ub} |")
        L.append("")
        L.append("> PQ parameter queries — flagged `IsParameterQuery = true` in the mashup document. "
                 "A `binary` parameter bound to a sample-file query holds the sample file the flow "
                 "transforms; typed value parameters hold their literal value.")
        L.append("")

    # sources
    L.append("## 2. Data Sources")
    L.append("")
    if not r["sources"]:
        L.append("_No direct external connectors found._")
        L.append("")
    else:
        L.append("| # | Type | Connection / Entity | Used by queries |")
        L.append("|---|------|---------------------|-----------------|")
        for i, (key, s) in enumerate(r["sources"].items(), 1):
            dq = ", ".join(f"`{q}`" for q in s["queries"])
            L.append(f"| {i} | **{s['kind']}** | `{s['detail']}` | {dq} |")
        L.append("")
        kinds = {k for k in r["sources"]}
        if "parameter" in kinds:
            L.append("> `parameter` = a sample-file binary parameter (PQ parameter query).")
            L.append("")
        if "upstream-dataflow" in kinds or "external-entity" in kinds:
            L.append("> Upstream-entity rows mean this flow reads a table published by ANOTHER dataflow — follow that name to the upstream flow that publishes it.")
            L.append("")

    # steps
    L.append("## 3. Transformation Steps (per query)")
    L.append("")
    if r["lint"]:
        L.append("> Lint flags (text heuristics on step expressions — review as hints, not gospel):")
        for c in sorted(r["lint"]):
            L.append(f"> - `{c}` — {_LINT_DOC[c]}")
        L.append("")
    for qname, info in r["steps_report"].items():
        src = info["source"]
        if src:
            src_txt = f"source: `{src[0]}`" + (f" — `{src[1]}`" if src[1] else "")
        else:
            src_txt = "source: (references another query)"
        load = info["load_enabled"]
        load_txt = {True: "→ loads to output", False: "**not loaded** (disabled)", None: "no load flag"}.get(load, "")
        L.append(f"### `{qname}`")
        L.append("")
        L.append(f"_{src_txt} · {load_txt}_")
        L.append("")
        if not info["steps"]:
            L.append("_no steps found_")
            L.append("")
            continue
        L.append("| # | Step name | Function | Lint |")
        L.append("|---|-----------|----------|------|")
        for i, s in enumerate(info["steps"], 1):
            fn = f"`{s['fn']}`" if s["fn"] else "—"
            fl = " ".join(f"`{c}`" for c in s["flags"]) if s["flags"] else ""
            L.append(f"| {i} | {s['name']} | {fn} | {fl} |")
        L.append("")

    # outputs
    L.append("## 4. Output Tables")
    L.append("")
    if not r["outputs"]:
        L.append("_No output entities declared._")
        L.append("")
    for o in r["outputs"]:
        L.append(f"### `{o['name']}`")
        L.append("")
        if o["description"]:
            L.append(f"> {o['description']}")
            L.append("")
        if o["refresh_location"]:
            L.append(f"- **Refresh location:** `{o['refresh_location']}`")
        L.append(f"- **Columns: {len(o['columns'])}**")
        L.append("")
        L.append("| Column | Type |")
        L.append("|--------|------|")
        for cname, ctype in o["columns"]:
            L.append(f"| {cname} | {ctype} |")
        L.append("")

    # lineage
    L.append("## 5. Lineage — output ← sources")
    L.append("")
    for o in r["outputs"]:
        lin = r["out_lineage"].get(o["name"], {})
        parts = [f"`{o['name']}`"]
        kind_map = {
            "parameter": "📁 sample-file param",
            "embedded-binary": "📄 binary doc",
            "upstream-dataflow": "⬆ upstream dataflow",
            "external-entity": "⬆ external entity",
        }
        for leaf, detail in lin.get("leaves", []):
            marker = kind_map.get(leaf, leaf)
            parts.append(f"{marker}: `{detail}`")
        for ext in lin.get("exts", []):
            parts.append(f"⬆ upstream dataflow: `{ext}`")
        L.append(" ← ".join(reversed(parts)) + "  ")
    L.append("")

    # conn overrides
    if r["conn_overrides"]:
        L.append("## 6. Connection Overrides")
        L.append("")
        for c in r["conn_overrides"]:
            L.append(f"- {json.dumps(c)}")
        L.append("")

    L.append("---")
    L.append(f"_Generated by pqdoc from `{r['file']}`_")
    L.append("")
    return "\n".join(L)


def render_summary(r):
    lines = [f"== {r['name']} ({r['file']}) =="]
    lines.append(f"  sources {len(r['sources'])} · params {len(r['params'])} · queries {r['query_count']} · outputs {len(r['outputs'])}")
    if r["lint"]:
        lines.append("  LINT  " + " · ".join(f"{c} ×{n}" for c, n in r["lint"].items()))
    for p in r["params"]:
        lines.append(f"    PAR  {p['name']} ({p['type']}, required={p['required']})  used by: {', '.join(p['used_by']) or '—'}")
    for key, s in r["sources"].items():
        lines.append(f"    SRC  {s['kind']:<18} {s['detail']}   ← {', '.join(s['queries'])}")
    for o in r["outputs"]:
        lin = r["out_lineage"].get(o["name"], {})
        parts = []
        for leaf, detail in lin.get("leaves", []):
            parts.append(f"{leaf}:{detail}")
        for ext in lin.get("exts", []):
            parts.append(f"UPSTREAM:{ext}")
        lines.append(f"    OUT  {o['name']} ({len(o['columns'])} cols)   ←  {' + '.join(parts) or '?'}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Web app mode (serve): paste page + JSON render endpoint
# ---------------------------------------------------------------------------
_PAGE = r"""<!doctype html>
<html lang="en-GB">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>pqdoc — Power Query M documentation</title>
<style>
:root{color-scheme:light dark}
body{font:15px/1.5 system-ui,sans-serif;margin:0;padding:1.5rem;max-width:60rem;margin-inline:auto}
h1{font-size:1.3rem;margin:0 0 1rem}
textarea{width:100%;min-height:14rem;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:.85rem;box-sizing:border-box}
.row{display:flex;flex-wrap:wrap;gap:.75rem;align-items:center;margin:.75rem 0}
.row label{display:flex;gap:.35rem;align-items:center}
input[type=text]{padding:.35rem .5rem;min-width:12rem}
button{padding:.45rem 1rem;cursor:pointer}
pre#summary{background:rgba(127,127,127,.12);padding:.75rem;overflow-x:auto;font-size:.8rem}
#out{border:1px solid rgba(127,127,127,.35);border-radius:.4rem;padding:1rem;margin-top:.75rem;overflow-x:auto}
#out table{border-collapse:collapse;margin:.5rem 0}
#out th,#out td{border:1px solid rgba(127,127,127,.4);padding:.2rem .5rem;font-size:.85rem}
#out code{font-size:.85em}
#out blockquote{border-left:3px solid rgba(127,127,127,.5);margin:.5rem 0;padding:.1rem .75rem;color:inherit;opacity:.85}
.err{color:#c0392b;font-weight:600}
</style>
</head>
<body>
<h1>pqdoc — document Power Query M</h1>
<div class="row">
  <label>Query name <input type="text" id="qname" placeholder="(optional — names a bare pasted query)"></label>
  <label><input type="checkbox" id="redact"> Redact secrets</label>
  <label>File <input type="file" id="file" accept=".json,.m,.txt,.pq"></label>
  <button id="go">Render</button>
  <button id="dl" disabled>Download .md</button>
</div>
<textarea id="mtext" placeholder="Paste M here — a whole Advanced Editor document, or a bare let ... in query. Or pick a .json / .m / .txt / .pq file."></textarea>
<pre id="summary" hidden></pre>
<div id="out" hidden></div>
<script>
"use strict";
const $ = id => document.getElementById(id);
const esc = s => s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
const inline = s => esc(s)
  .replace(/\*\*([^*]+)\*\*/g,"<strong>$1</strong>")
  .replace(/`([^`]+)`/g,"<code>$1</code>");
// Minimal markdown renderer: headings, pipe tables, bold, inline code,
// blockquotes, bullet lists, hr. No libraries.
function mdToHtml(md){
  const lines = md.split("\n");
  const out = [];
  let i = 0;
  while (i < lines.length){
    const line = lines[i];
    let m;
    if ((m = line.match(/^(#{1,6})\s+(.*)$/))){
      out.push(`<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`); i++; continue;
    }
    if (/^\s*(-{3,}|\*{3,})\s*$/.test(line)){ out.push("<hr>"); i++; continue; }
    if (/^\s*>/.test(line)){
      const buf = [];
      while (i < lines.length && /^\s*>/.test(lines[i])){
        buf.push(lines[i].replace(/^\s*>\s?/,"")); i++;
      }
      out.push("<blockquote>" + inline(buf.join(" ")) + "</blockquote>"); continue;
    }
    if (/^\s*[-*]\s+/.test(line)){
      const buf = [];
      while (i < lines.length && /^\s*[-*]\s+/.test(lines[i])){
        buf.push("<li>" + inline(lines[i].replace(/^\s*[-*]\s+/,"")) + "</li>"); i++;
      }
      out.push("<ul>" + buf.join("") + "</ul>"); continue;
    }
    if (/^\s*\|/.test(line)){
      const rows = [];
      while (i < lines.length && /^\s*\|/.test(lines[i])){ rows.push(lines[i].trim()); i++; }
      let t = "<table>";
      rows.forEach((r, idx) => {
        const cells = r.replace(/^\||\|$/g,"").split("|").map(c => inline(c.trim()));
        if (cells.every(c => /^:?-{2,}:?$/.test(c))) return;  // separator row
        const tag = idx === 0 ? "th" : "td";
        t += "<tr>" + cells.map(c => `<${tag}>${c}</${tag}>`).join("") + "</tr>";
      });
      out.push(t + "</table>"); continue;
    }
    if (line.trim() === ""){ i++; continue; }
    out.push("<p>" + inline(line) + "</p>"); i++;
  }
  return out.join("\n");
}
let lastMarkdown = "";
async function render(){
  const body = {text: $("mtext").value, name: $("qname").value.trim(), redact: $("redact").checked};
  const out = $("out"), sum = $("summary"), dl = $("dl");
  out.hidden = sum.hidden = true; dl.disabled = true;
  try{
    const res = await fetch("/render", {method:"POST",
      headers:{"Content-Type":"application/json"}, body:JSON.stringify(body)});
    const data = await res.json();
    if (data.error){ out.innerHTML = `<p class="err">${esc(data.error)}</p>`; out.hidden = false; return; }
    lastMarkdown = data.markdown;
    out.innerHTML = mdToHtml(data.markdown);
    sum.textContent = data.summary;
    out.hidden = sum.hidden = false;
    dl.disabled = false;
  }catch(e){
    out.innerHTML = `<p class="err">${esc(String(e))}</p>`; out.hidden = false;
  }
}
$("go").addEventListener("click", render);
$("mtext").addEventListener("keydown", e => { if ((e.ctrlKey||e.metaKey) && e.key === "Enter") render(); });
$("file").addEventListener("change", function(){
  const f = this.files[0];
  if (!f) return;
  const rd = new FileReader();
  rd.onload = () => { $("mtext").value = rd.result; };
  rd.readAsText(f);
});
$("dl").addEventListener("click", () => {
  const blob = new Blob([lastMarkdown], {type:"text/markdown"});
  const a = document.createElement("a");
  const m = lastMarkdown.match(/^#\s+(.+)$/m);
  a.download = ((m ? m[1] : "pqdoc").replace(/[^\w -]+/g,"").trim().replace(/\s+/g,"-").toLowerCase()) + ".pqdoc.md";
  a.href = URL.createObjectURL(blob);
  a.click();
  URL.revokeObjectURL(a.href);
});
</script>
</body>
</html>
"""


class _Handler(BaseHTTPRequestHandler):
    server_version = "pqdoc"

    def log_message(self, fmt, *args):
        pass  # keep the terminal quiet; errors still surface via the page

    def _json(self, code, obj):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.split("?")[0] in ("/", ""):
            body = _PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        else:
            self._json(404, {"error": "not found"})

    def do_POST(self):
        if self.path.split("?")[0] != "/render":
            self._json(404, {"error": "not found"})
            return
        try:
            length = int(self.headers.get("Content-Length") or 0)
            payload = json.loads(self.rfile.read(length) or b"{}")
            if not isinstance(payload, dict):
                raise ValueError("expected a JSON object")
        except Exception as e:
            self._json(400, {"error": f"bad request: {e}"})
            return
        try:
            r = build_report_from_text(payload.get("text") or "",
                                        name=payload.get("name") or None)
            if payload.get("redact"):
                apply_redaction(r)
            self._json(200, {"markdown": render_markdown(r),
                             "summary": render_summary(r)})
        except Exception as e:
            self._json(400, {"error": f"{e!r}"})


def make_server(host="0.0.0.0", port=8000):
    """Bind the serve-mode HTTP server. Port 0 picks an ephemeral port —
    callers discover it via server.server_address[1]."""
    return ThreadingHTTPServer((host, port), _Handler)


def serve_main(argv):
    ap = argparse.ArgumentParser(
        prog="pqdoc.py serve",
        description="Serve the pqdoc paste page (HTTP)")
    ap.add_argument("--host", default="0.0.0.0", help="bind address (default 0.0.0.0)")
    ap.add_argument("--port", type=int, default=8000, help="bind port (default 8000)")
    args = ap.parse_args(argv)
    try:
        httpd = make_server(args.host, args.port)
    except OSError as e:
        print(f"!! cannot bind {args.host}:{args.port}: {e}", file=sys.stderr)
        sys.exit(1)
    host, port = httpd.server_address[0], httpd.server_address[1]
    print(f"pqdoc serve — http://{host}:{port}/ — Ctrl-C to stop")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv[:1] == ["serve"]:
        serve_main(argv[1:])
        return
    ap = argparse.ArgumentParser(description="Document Power BI dataflow export JSON files")
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--outdir", default=None)
    ap.add_argument("--redact", action="store_true",
                    help="mask secret-like values (client ids/secrets/tokens, connection-string "
                         "credentials) in the generated markdown")
    ap.add_argument("--name", default=None,
                    help="name for a pasted single-query M file (a bare let ... in with no "
                         "shared headers); defaults to the input file's stem")
    args = ap.parse_args(argv)

    ok, reports = [], []
    for f in args.files:
        if not os.path.isfile(f):
            print(f"!! missing: {f}", file=sys.stderr)
            continue
        try:
            reports.append(build_report(f, name=args.name))
            ok.append(f)
        except Exception as e:
            print(f"!! failed: {f}: {e!r}", file=sys.stderr)

    if args.redact:
        for r in reports:
            apply_redaction(r)

    if ok:
        out_dir = args.outdir or os.path.dirname(os.path.abspath(ok[0]))
        os.makedirs(out_dir, exist_ok=True)
    for r in reports:
        md = os.path.join(out_dir, slugify(r["name"]) + ".pqdoc.md")
        with open(md, "w") as fh:
            fh.write(render_markdown(r))
        print(f"wrote {md}")
    for r in reports:
        print()
        print(render_summary(r))
        print()


if __name__ == "__main__":
    main()
