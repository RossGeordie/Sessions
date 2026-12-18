# pqdoc

Power BI Dataflow (Gen1 / Power Query) export JSON → Markdown documentation tool.

Two interchangeable implementations live here: **`pqdoc.py`** (Python 3) and
**`pqdoc.ps1`** (PowerShell 7+, verified on 7.7; written without PS7-only
syntax so Windows PowerShell 5.1 should also work — untested). They are
kept output-identical — same markdown bytes, same stdout summary, same serve
payloads — verified by the parity harness in `tests/parity/`.

Reads one or more dataflow export JSON files (exported from Power BI / Fabric
dataflows) and produces a per-dataflow Markdown document covering:

1. **Parameters** — every PQ parameter query (`IsParameterQuery`), with type,
   required flag, value/source and which queries use it
2. **All data sources** — connector + connection string / upstream dataflow
   entity, and which queries use them
3. **Transformation steps** — every step, named, in order, with the PQ function
   each one calls
4. **Output tables** — entities with columns (name + type), refresh location
   and load status
5. **Lineage** — each output table traced back to its ultimate source(s)

> The three documents in `out/` are curated for publication: source file paths and SharePoint URLs are redacted in those files only. `pqdoc.py` itself is generic — it emits exactly what each export contains, with no redaction of its own.

## Usage

```
python3 pqdoc.py [-o OUTDIR] [--redact] [--name NAME] file.json [more.json ...]
python3 pqdoc.py serve [--host HOST] [--port PORT]
```

PowerShell — identical flags, identical behaviour:

```
pwsh -NoProfile -File pqdoc.ps1 [-o OUTDIR] [--redact] [--name NAME] file.json [more.json ...]
pwsh -NoProfile -File pqdoc.ps1 serve [--host HOST] [--port PORT]
```

Each input produces one `<dataflow-name>.pqdoc.md`, named after the dataflow
inside the export. The script does not glob — let the shell expand wildcards.
Missing or unparseable inputs are reported on stderr (`!! missing:` /
`!! failed:`) and the rest of the run continues.

### Single export

```bash
python3 pqdoc.py "parkrun_Participation - 2026.json"
```

Without `-o`, output lands next to the first input file.

### Multiple exports in one run

```bash
python3 pqdoc.py "flow one.json" "flow two.json" "flow three.json"
# or let the shell expand a glob:
python3 pqdoc.py exports/*.json
```

### Output folder

`-o` / `--outdir` sends every generated document to one directory (created if
it doesn't exist):

```bash
python3 pqdoc.py exports/*.json -o docs/
```

### Redacted or not

Default output is raw — exactly what the export contains. Add `--redact` when
the documents will be shared and may carry client ids, secrets or tokens (see
*Redacting exports* below):

```bash
python3 pqdoc.py "parkrun_Participation - 2026.json" --redact -o docs/
```

### Pasted M text (paste mode)

The file list accepts `.json` as well as `.m` / `.txt` / `.pq` files. Detection
is by content, not extension: each file is tried as JSON first, and anything
that does not parse as a dataflow export (no `pbi:mashup` key) is treated as
raw Power Query M text. This covers pasting straight out of Power BI Desktop's
Advanced Editor into a scratch file:

```bash
# a full Advanced-Editor document (shared declarations) — CRLF is fine
python3 pqdoc.py pasted.m

# a bare single query (let ... in ..., no shared header) — name it yourself
python3 pqdoc.py pasted.m --name MyQuery
```

A bare single query is synthesised into one query: `--name` names it when
given, otherwise the input file's stem is used (Power BI Desktop's Advanced
Editor shows a single query without its name, so this is the common case).
Export-metadata sections — output entities, load flags, connection overrides —
render their usual empty-state messages for pasted input, and the section 5
lineage stays empty; nothing is invented. Sources, steps and parameters within
the pasted queries are documented as usual.

## Web app mode (`serve`)

```bash
python3 pqdoc.py serve [--host HOST] [--port PORT]
```

Defaults to `0.0.0.0:8000`; the flags override. Opening the page gives you a
textarea for pasting M, an optional query-name field (names a bare pasted
query), a redact checkbox, a file picker accepting `.json` / `.m` / `.txt` /
`.pq` (read client-side, no upload), and a Render button. The results area
shows the rendered markdown, the stdout-style summary, and a Download .md
button. The server does the same per-file detection as the CLI — paste an
export JSON or M text, it routes accordingly. `POST /render` takes
`{text, name, redact}` and returns `{markdown, summary}`; anything other than
`GET /` and `POST /render` is a 404. A bind failure (port in use) prints a
clear message and exits 1.

## Tests

```bash
python3 -m unittest discover -s /home/oc/scripts/pqdoc/tests -v
```

The suite covers the JSON export path, pasted full documents (CRLF included),
bare single queries named via `--name` or file stem, redaction of credential
assignments, lint flags firing on a deliberately inefficient fixture query, and
a live-server `POST /render` round-trip on an ephemeral port. Fixtures live in
`tests/fixtures/`.

### Cross-language parity

```bash
tests/parity/verify_cli.sh    # CLI: every fixture × {plain, --redact, --name, multi-file}
python3 tests/parity/verify_serve.py   # serve: GET / + POST /render payloads
```

Both harnesses diff `pqdoc.py` against `pqdoc.ps1` and must be clean before
committing. **Maintenance rule: a logic change in one implementation is not
done until the other mirrors it and both harnesses pass.**

## Lint flags

`pqdoc.py` heuristically flags inefficient step patterns and marks them in the generated
markdown (a `Lint` column per step, a legend under section 3, and a summary line on stdout):

- `PQ-O2N2` — correlated per-row table scan: a row lambda scans/filters the whole table per row (O(rows²)). Fix: one `Table.Group` pass, join back.
- `PQ-N1` — per-row call into another query/source from inside a row lambda: N+1 source round-trips. Fix: hoist out of the lambda, or load both sides and merge.
- `PQ-RC` — `Table.RowCount(Table.SelectRows(...))` as an existence test. Fix: `Table.IsEmpty(...)`.
- `PQ-ROWPARSE` — row-by-row parse/convert inside a row lambda. Fix: column-level `Table.TransformColumns`.

Flags are text heuristics on step expressions — review them as hints, not gospel.

## Redacting exports (`--redact`)

Default output is raw — everything the export contains, verbatim. Pass `--redact` when the
generated document itself will be shared and the export carries client ids or secrets:

- parameter values whose NAME looks secret-like (client id/secret, token, password, key…) are replaced wholesale with `«redacted»`
- credential assignments inside any string (`password=…`, `clientsecret=…`, `sig=…`, `AccountKey=…`) have their value masked
- long opaque tokens (40+ char base64-ish runs) are masked

It is a text heuristic — review generated documents before publishing. It does NOT redact
tenant/site URLs or local file paths; those are environment-specific and left to the user
(the three examples in `out/` are curated separately for publication).
