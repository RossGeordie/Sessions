# pqdoc

Power BI Dataflow (Gen1 / Power Query) export JSON → Markdown documentation tool.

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
python3 pqdoc.py [-o OUTDIR] [--redact] file.json [more.json ...]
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
