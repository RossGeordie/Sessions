# SharePoint_People - 2026

- **File:** `SharePoint_People - 2026.json`
- **Modified:** 2026-03-06T10:31:03.0470227+00:00
- **Storage output format (ppdf:outputFileFormat):** Csv
- **Shared queries:** 7
- **Parameters:** 0
- **Consumes upstream dataflows** (PowerPlatformDataflows connection)

> **Note — the "Csv" storage label:** Gen1 dataflow tables are typed tables, not CSV files. The `.csv` names in the storage locations below are the dataflow engine's refresh-payload artifacts — transient files written to the dataflow's storage account on each refresh; they cannot be extracted and consumed as CSV. The table schemas in section 4 are the real structure.

## 1. Parameters

_No parameters — this dataflow declares no parameter queries._

## 2. Data Sources

| # | Type | Connection / Entity | Used by queries |
|---|------|---------------------|-----------------|
| 1 | **upstream-dataflow** | `SharePointFiles_Participation  (dataflow 772cfc8a…)` | `SharePointFiles_Participation_2026` |
| 2 | **upstream-dataflow** | `SharePointFiles_Volunteers  (dataflow 10675b1b…)` | `SharePointFiles_Volunteers_2026` |

## 3. Transformation Steps (per query)

### `People`

_source: (references another query) · → loads to output_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | `List.RemoveNulls` |
| 2 | Converted to table | `Table.FromList` |
| 3 | Renamed columns | `Table.RenameColumns` |
| 4 | Changed column type | `Table.TransformColumnTypes` |
| 5 | Filtered rows | `Table.SelectRows` |
| 6 | Merged queries | `Table.NestedJoin` |
| 7 | Expanded People_parkruns | `Table.ExpandTableColumn` |
| 8 | Merged queries 1 | `Table.NestedJoin` |
| 9 | Expanded People_Volunteers | `Table.ExpandTableColumn` |
| 10 | Inserted conditional column | `Table.AddColumn` |
| 11 | Changed column type 1 | `Table.TransformColumnTypes` |
| 12 | Removed columns | `Table.RemoveColumns` |
| 13 | Replaced value | `Table.ReplaceValue` |

### `People_parkruns`

_source: (references another query) · no load flag_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | — |
| 2 | Filtered rows | `Table.SelectRows` |
| 3 | Grouped rows | `Table.Group` |

### `People_Volunteers`

_source: (references another query) · no load flag_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | — |
| 2 | Grouped rows | `Table.Group` |

### `SharePointFiles_Participation_2026`

_source: `upstream-dataflow` — `SharePointFiles_Participation  (dataflow 772cfc8a…)` · no load flag_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | `PowerPlatform.Dataflows` |
| 2 | Navigation 1 | — |
| 3 | Navigation 2 | — |
| 4 | Navigation 3 | — |
| 5 | Navigation 4 | — |
| 6 | Changed column type | `Table.TransformColumnTypes` |

### `SharePointFiles_Volunteers_2026`

_source: `upstream-dataflow` — `SharePointFiles_Volunteers  (dataflow 10675b1b…)` · no load flag_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | `PowerPlatform.Dataflows` |
| 2 | Navigation 1 | — |
| 3 | Navigation 2 | — |
| 4 | Navigation 3 | — |
| 5 | Navigation 4 | — |

### `SharePointFiles_People_Events`

_source: (references another query) · → loads to output_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | — |
| 2 | Remove Blank PakrunID | `Table.SelectRows` |
| 3 | Grouped rows | `Table.Group` |

### `SharePointFiles_People_Volunteers`

_source: (references another query) · → loads to output_

| # | Step name | Function |
|---|-----------|----------|
| 1 | Source | — |
| 2 | Grouped rows | `Table.Group` |

## 4. Output Tables

### `People`

- **Refresh location:** `People.csv`
- **Columns: 9**

| Column | Type |
|--------|------|
| parkrunID | int64 |
| parkruns Completed | double |
| RunClub | double |
| VolunteerClub | double |
| Club | string |
| Gender | string |
| Volunteering Completed | double |
| Roles Completed | int64 |
| Participant | string |

### `SharePointFiles_People_Events`

- **Refresh location:** `SharePointFiles_People_Events.csv`
- **Columns: 10**

| Column | Type |
|--------|------|
| LocationID | int64 |
| ParkrunID | int64 |
| Name | string |
| Events | int64 |
| CT | time |
| TT | time |
| CP | int64 |
| TP | int64 |
| CG | double |
| TG | double |

### `SharePointFiles_People_Volunteers`

- **Refresh location:** `SharePointFiles_People_Volunteers.csv`
- **Columns: 5**

| Column | Type |
|--------|------|
| LocationID | int64 |
| ParkrunID | int64 |
| Roles Completed | int64 |
| Name | string |
| Volunteering Completed | int64 |

## 5. Lineage — output ← sources

⬆ upstream dataflow: `SharePointFiles_Volunteers (dataflow 10675b1b…)` ← ⬆ upstream dataflow: `SharePointFiles_Participation (dataflow 772cfc8a…)` ← `People`  
⬆ upstream dataflow: `SharePointFiles_Participation (dataflow 772cfc8a…)` ← `SharePointFiles_People_Events`  
⬆ upstream dataflow: `SharePointFiles_Volunteers (dataflow 10675b1b…)` ← `SharePointFiles_People_Volunteers`  

## 6. Connection Overrides

- {"path": "PowerPlatformDataflows", "kind": "PowerPlatformDataflows", "provider": "CdsA", "authenticationKind": null, "environmentName": null, "apiName": null, "connectionName": "{\"kind\":\"PowerPlatformDataflows\",\"path\":\"PowerPlatformDataflows\"}", "audience": null}

---
_Generated by pqdoc from `SharePoint_People - 2026.json`_
