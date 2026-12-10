# parkrun_Participation - 2026

- **File:** `parkrun_Participation - 2026.json`
- **Modified:** 2026-03-05T22:15:18.5504998+00:00
- **Shared queries:** 9
- **Parameters:** 1
- **Lint:** clean — no inefficient step patterns flagged

## 1. Parameters

| Parameter | Type | Required | Value / source | Used by |
|-----------|------|----------|----------------|---------|
| `Parameter` | binary | no | `#"Sample file"` | `Transform Sample file`, `Transform file` |

> PQ parameter queries — flagged `IsParameterQuery = true` in the mashup document. A `binary` parameter bound to a sample-file query holds the sample file the flow transforms; typed value parameters hold their literal value.

## 2. Data Sources

| # | Type | Connection / Entity | Used by queries |
|---|------|---------------------|-----------------|
| 1 | **SharePoint.Files** | `https://«redacted-tenant».sharepoint.com/sites/«redacted-site»/` | `SharePointFiles_All` |
| 2 | **SharePoint.Tables** | `https://«redacted-tenant».sharepoint.com/sites/«redacted-site»/` | `TrackedEvents_Base` |
| 3 | **parameter** | `binary/parameter sample` | `Parameter` |
| 4 | **embedded-binary** | `document of [Content] from upstream query` | `Transform Sample file`, `Transform file` |

## 3. Transformation Steps (per query)

### `SharePointFiles_All`

_source: `SharePoint.Files` — `https://«redacted-tenant».sharepoint.com/sites/«redacted-site»/` · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | `SharePoint.Files` |  |
| 2 | Filtered Rows | `Table.SelectRows` |  |
| 3 | Removed other columns | `Table.SelectColumns` |  |
| 4 | Split column by delimiter | `Table.SplitColumn` |  |
| 5 | Filtered Rows1 | `Table.SelectRows` |  |
| 6 | Merged Queries | `Table.NestedJoin` |  |
| 7 | Expanded TrackedEvents_Base | `Table.ExpandTableColumn` |  |

### `TrackedEvents_Base`

_source: `SharePoint.Tables` — `https://«redacted-tenant».sharepoint.com/sites/«redacted-site»/` · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | `SharePoint.Tables` |  |
| 2 | Navigation 1 | — |  |
| 3 | Removed other columns | `Table.SelectColumns` |  |
| 4 | Changed column type | `Table.TransformColumnTypes` |  |

### `SharePointFiles_Participation_OLD`

_source: (references another query) · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | — |  |
| 2 | Filtered Rows | `Table.SelectRows` |  |
| 3 | Removed Other Columns | `Table.SelectColumns` |  |
| 4 | GetEventNumber | `Table.TransformColumns` |  |
| 5 | Renamed Columns | `Table.RenameColumns` |  |
| 6 | Added Custom1 | `Table.AddColumn` |  |
| 7 | Added Custom | `Table.AddColumn` |  |
| 8 | Expanded DataTables | `Table.ExpandTableColumn` |  |
| 9 | Expanded Data | `Table.ExpandTableColumn` |  |
| 10 | Removed columns 1 | `Table.RemoveColumns` |  |
| 11 | Renamed Expanded Columns | `Table.RenameColumns` |  |
| 12 | Inserted Text After Delimiter | `Table.AddColumn` |  |
| 13 | Split Column by Delimiter | `Table.SplitColumn` |  |
| 14 | Inserted Text Before Delimiter | `Table.AddColumn` |  |
| 15 | Removed Columns | `Table.RemoveColumns` |  |
| 16 | Split Column by Delimiter1 | `Table.SplitColumn` |  |
| 17 | Added Custom club1 | `Table.AddColumn` |  |
| 18 | Replaced Errors | `Table.ReplaceErrorValues` |  |
| 19 | Renamed Columns2 | `Table.RenameColumns` |  |
| 20 | Added Custom club2 | `Table.AddColumn` |  |
| 21 | Replaced Errors1 | `Table.ReplaceErrorValues` |  |
| 22 | Removed Columns1 | `Table.RemoveColumns` |  |
| 23 | Duplicated Column | `Table.DuplicateColumn` |  |
| 24 | Split Column by Delimiter2 | `Table.SplitColumn` |  |
| 25 | Changed Type | `Table.TransformColumnTypes` |  |
| 26 | Inserted Hour | `Table.AddColumn` |  |
| 27 | Inserted Minute | `Table.AddColumn` |  |
| 28 | Inserted Second | `Table.AddColumn` |  |
| 29 | Added Custom2 | `Table.AddColumn` |  |
| 30 | Changed Type1 | `Table.TransformColumnTypes` |  |
| 31 | Removed Columns2 | `Table.RemoveColumns` |  |
| 32 | Inserted Minute1 | `Table.AddColumn` |  |
| 33 | Inserted Hour1 | `Table.AddColumn` |  |
| 34 | Added Custom3 | `Table.AddColumn` |  |
| 35 | Changed Type2 | `Table.TransformColumnTypes` |  |
| 36 | Removed Columns3 | `Table.RemoveColumns` |  |
| 37 | Extracted Text Before Delimiter | `Table.TransformColumns` |  |
| 38 | Changed Type3 | `Table.TransformColumnTypes` |  |
| 39 | Divided Column | `Table.TransformColumns` |  |
| 40 | Renamed Columns3 | `Table.RenameColumns` |  |
| 41 | Changed Type4 | `Table.TransformColumnTypes` |  |
| 42 | Replaced value | `Table.ReplaceValue` |  |
| 43 | Transform columns | `Table.TransformColumnTypes` |  |
| 44 | Replace errors | `Table.ReplaceErrorValues` |  |

### `SharePointFiles_Participation`

_source: (references another query) · → loads to output_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | — |  |
| 2 | Filtered Rows | `Table.SelectRows` |  |
| 3 | Removed Other Columns | `Table.SelectColumns` |  |
| 4 | GetEventNumber | `Table.TransformColumns` |  |
| 5 | Renamed Columns | `Table.RenameColumns` |  |
| 6 | Added Custom1 | `Table.AddColumn` |  |
| 7 | Filtered hidden files | `Table.SelectRows` |  |
| 8 | Transform columns | `Table.TransformColumnTypes` |  |
| 9 | Replace errors | `Table.ReplaceErrorValues` |  |
| 10 | Invoke custom function | `Table.AddColumn` |  |
| 11 | Removed columns | `Table.RemoveColumns` |  |
| 12 | Expanded table column | `Table.ExpandTableColumn` |  |
| 13 | Changed column type | `Table.TransformColumnTypes` |  |

### `Sample file`

_source: (references another query) · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | — |  |
| 2 | Filtered Rows | `Table.SelectRows` |  |
| 3 | Removed Other Columns | `Table.SelectColumns` |  |
| 4 | GetEventNumber | `Table.TransformColumns` |  |
| 5 | Renamed Columns | `Table.RenameColumns` |  |
| 6 | Added Custom1 | `Table.AddColumn` |  |
| 7 | Filtered hidden files | `Table.SelectRows` |  |
| 8 | Navigation | — |  |

### `Parameter`

_source: `parameter` — `binary/parameter sample` · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Parameter | — |  |

### `Transform Sample file`

_source: `embedded-binary` — `document of [Content] from upstream query` · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | `Excel.Workbook` |  |
| 2 | Navigation | — |  |
| 3 | Renamed Expanded Columns | `Table.RenameColumns` |  |
| 4 | Inserted Text After Delimiter | `Table.AddColumn` |  |
| 5 | Split Column by Delimiter | `Table.SplitColumn` |  |
| 6 | Inserted Text Before Delimiter | `Table.AddColumn` |  |
| 7 | Removed Columns | `Table.RemoveColumns` |  |
| 8 | Parkruns to Whole Number | `Table.TransformColumnTypes` |  |
| 9 | Replace parkrun counts for invalid parkrunID's | `Table.ReplaceErrorValues` |  |
| 10 | Split Column by Delimiter1 | `Table.SplitColumn` |  |
| 11 | Added Custom club1 | `Table.AddColumn` |  |
| 12 | Replaced Errors | `Table.ReplaceErrorValues` |  |
| 13 | Renamed Columns2 | `Table.RenameColumns` |  |
| 14 | Added Custom club2 | `Table.AddColumn` |  |
| 15 | Replaced Errors1 | `Table.ReplaceErrorValues` |  |
| 16 | Removed Columns1 | `Table.RemoveColumns` |  |
| 17 | Duplicated Column | `Table.DuplicateColumn` |  |
| 18 | Split Column by Delimiter2 | `Table.SplitColumn` |  |
| 19 | Changed column type | `Table.TransformColumnTypes` |  |
| 20 | Inserted Hour | `Table.AddColumn` |  |
| 21 | Inserted Minute | `Table.AddColumn` |  |
| 22 | Inserted Second | `Table.AddColumn` |  |
| 23 | Added Custom2 | `Table.AddColumn` |  |
| 24 | Changed Type1 | `Table.TransformColumnTypes` |  |
| 25 | Removed Columns2 | `Table.RemoveColumns` |  |
| 26 | Inserted Minute1 | `Table.AddColumn` |  |
| 27 | Inserted Hour1 | `Table.AddColumn` |  |
| 28 | Added Custom3 | `Table.AddColumn` |  |
| 29 | Removed Columns3 | `Table.RemoveColumns` |  |
| 30 | Extracted Text Before Delimiter | `Table.TransformColumns` |  |
| 31 | Changed column type 1 | `Table.TransformColumnTypes` |  |
| 32 | Replace Age Grade % with null | `Table.ReplaceErrorValues` |  |
| 33 | Divided Column | `Table.TransformColumns` |  |
| 34 | Renamed Columns3 | `Table.RenameColumns` |  |
| 35 | Replaced value | `Table.ReplaceValue` |  |
| 36 | Removed columns 1 | `Table.RemoveColumns` |  |

### `Transform file`

_source: `embedded-binary` — `document of [Content] from upstream query` · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | `Excel.Workbook` |  |
| 2 | Navigation | — |  |
| 3 | Renamed Expanded Columns | `Table.RenameColumns` |  |
| 4 | Inserted Text After Delimiter | `Table.AddColumn` |  |
| 5 | Split Column by Delimiter | `Table.SplitColumn` |  |
| 6 | Inserted Text Before Delimiter | `Table.AddColumn` |  |
| 7 | Removed Columns | `Table.RemoveColumns` |  |
| 8 | Parkruns to Whole Number | `Table.TransformColumnTypes` |  |
| 9 | Replace parkrun counts for invalid parkrunID's | `Table.ReplaceErrorValues` |  |
| 10 | Split Column by Delimiter1 | `Table.SplitColumn` |  |
| 11 | Added Custom club1 | `Table.AddColumn` |  |
| 12 | Replaced Errors | `Table.ReplaceErrorValues` |  |
| 13 | Renamed Columns2 | `Table.RenameColumns` |  |
| 14 | Added Custom club2 | `Table.AddColumn` |  |
| 15 | Replaced Errors1 | `Table.ReplaceErrorValues` |  |
| 16 | Removed Columns1 | `Table.RemoveColumns` |  |
| 17 | Duplicated Column | `Table.DuplicateColumn` |  |
| 18 | Split Column by Delimiter2 | `Table.SplitColumn` |  |
| 19 | Changed column type | `Table.TransformColumnTypes` |  |
| 20 | Inserted Hour | `Table.AddColumn` |  |
| 21 | Inserted Minute | `Table.AddColumn` |  |
| 22 | Inserted Second | `Table.AddColumn` |  |
| 23 | Added Custom2 | `Table.AddColumn` |  |
| 24 | Changed Type1 | `Table.TransformColumnTypes` |  |
| 25 | Removed Columns2 | `Table.RemoveColumns` |  |
| 26 | Inserted Minute1 | `Table.AddColumn` |  |
| 27 | Inserted Hour1 | `Table.AddColumn` |  |
| 28 | Added Custom3 | `Table.AddColumn` |  |
| 29 | Removed Columns3 | `Table.RemoveColumns` |  |
| 30 | Extracted Text Before Delimiter | `Table.TransformColumns` |  |
| 31 | Changed column type 1 | `Table.TransformColumnTypes` |  |
| 32 | Replace Age Grade % with null | `Table.ReplaceErrorValues` |  |
| 33 | Divided Column | `Table.TransformColumns` |  |
| 34 | Renamed Columns3 | `Table.RenameColumns` |  |
| 35 | Replaced value | `Table.ReplaceValue` |  |
| 36 | Removed columns 1 | `Table.RemoveColumns` |  |

### `SharePointFiles_Participation error check`

_source: (references another query) · no load flag_

| # | Step name | Function | Lint |
|---|-----------|----------|------|
| 1 | Source | — |  |
| 2 | Kept errors | `Table.SelectRowsWithErrors` |  |

## 4. Output Tables

### `SharePointFiles_Participation`

- **Refresh location:** `SharePointFiles_Participation.csv`
- **Columns: 17**

| Column | Type |
|--------|------|
| Event | int64 |
| LocationID | int64 |
| EKey | string |
| Category | string |
| FinishPosition | int64 |
| Participant | string |
| LINK | string |
| Gender | string |
| Age Grade | double |
| Club | string |
| Note | string |
| ParkrunID | string |
| parkruns | int64 |
| Volunteer Club | int64 |
| parkun Club | int64 |
| Time | time |
| FinishMinute | int64 |

## 5. Lineage — output ← sources

SharePoint.Tables: `https://«redacted-tenant».sharepoint.com/sites/«redacted-site»/` ← `SharePointFiles_Participation`  

## 6. Connection Overrides

- {"path": "https://«redacted-tenant».sharepoint.com/sites/«redacted-site»", "kind": "SharePoint", "provider": "CdsA", "authenticationKind": null, "environmentName": null, "apiName": null, "connectionName": "{\"kind\":\"SharePoint\",\"path\":\"https://«redacted-tenant».sharepoint.com/sites/«redacted-site»\"}", "audience": null}

---
_Generated by pqdoc from `parkrun_Participation - 2026.json`_
