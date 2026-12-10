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
