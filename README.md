# Power Query Clipboard Manager (`pq-clip`)

A cross-platform standalone tool suite (for **Windows** and **macOS**) to store, edit, scaffold, and restore Power Query queries and folder hierarchies with full metadata as paste-ready clipboard objects for Power BI Desktop, Excel, and Power Query Online.

---

## 1. The Core Problem & Technical Explanation

When you select and copy queries or folders in the **Queries** pane of Power Query (Power BI Desktop, Excel, or Power Query Online):

1. **Multiple Clipboard Formats Registered:**
   - **`Microsoft Mashup Format`** (Registered Custom Clipboard Format): Contains a structured XML package (`xmlns="http://schemas.microsoft.com/DataMashup"`) carrying all query definitions, folder/group nesting hierarchies, descriptions, load flags (`LoadToReport`), parameters (`IsParameterQuery`), and connection modes (`IsDirectQuery`).
   - **`CF_UNICODETEXT` / `public.utf8-plain-text`**: Standard text format containing either a summary or the bare M formula.

2. **Why Pasting Text Back into Power Query Fails:**
   - When you paste into a text editor (Notepad, VS Code), the editor only accepts plain text and drops the custom `"Microsoft Mashup Format"`.
   - When you copy text back from an IDE/text editor, the clipboard only has standard plain text.
   - Power Query's **Paste** command in the Queries pane specifically checks for the registered clipboard format **`Microsoft Mashup Format`**. If that format is missing, Power Query **disables or ignores the Paste command in the navigation pane**, forcing you to manually create blank queries one-by-one and paste formulas into the Advanced Editor.

3. **Freeware Availability Assessment:**
   - **NirSoft InsideClipboard**: Can dump raw clipboard memory to proprietary binary `.clp` files on Windows, but they are not human-readable, not cross-platform, and cannot generate metadata skeletons from raw M code.
   - **Ben Gribaudo's DataMashup Cmdlets**: Designed for inspecting `.pbix`/`.xlsx` files on disk, not the live system clipboard.
   - **Conclusion**: No dedicated freeware tool existed to bridge human-readable storage, scaffolding, and live cross-platform clipboard injection. Therefore, this tool suite was built from scratch.

---

## 2. Tools Included

| Tool | Platform | Dependencies | Description |
|---|---|---|---|
| [`standalone_pq_clip.py`](file:///Users/juanignacioterraza/.gemini/antigravity/scratch/work%20related/pq_clipboard/standalone_pq_clip.py) | macOS & Windows | **None** (Pure Python 3 standard library + native OS APIs) | Single-file portable CLI script for any machine. |
| [`pq-clip.ps1`](file:///Users/juanignacioterraza/.gemini/antigravity/scratch/work%20related/pq_clipboard/pq-clip.ps1) | Windows | **None** (Built-in PowerShell 5.1+ / PowerShell 7) | Native PowerShell script using Windows .NET clipboard APIs. |
| `pq_clipboard` package | macOS & Windows | Pure Python 3 standard library | Modular Python package for scripting and automation. |

---

## 3. Human-Readable Storage Formats

You can store your copied queries in any of these formats:

### Format A: YAML (Recommended for Git & Human Editing)
```yaml
# Power Query Mashup Definition
metadata:
  client: PBIDesktop
  version: 2.128.0.0
  culture: en-US
  safe_combine: true
items:
  - group: "Data Warehouse"
    items:
      - group: "Dimensions"
        items:
          - name: "DimCustomer"
            load_to_report: true
            is_parameter_query: false
            group: "Data Warehouse/Dimensions"
            formula: |
              let
                  Source = Sql.Database("sql-prod.database.windows.net", "DW"),
                  DimCustomer = Source{[Schema="dbo",Item="DimCustomer"]}[Data]
              in
                  DimCustomer

          - name: "ApiBaseUrl"
            load_to_report: false
            is_parameter_query: true
            formula: |
              "https://api.example.com" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
```

### Format B: Folder Mode (Multi-File Workspace)
Exports a folder matching the Power Query group hierarchy, where each query is its own `.pq` file:
```
my_queries/
  ├── manifest.json
  └── Data Warehouse/
      └── Dimensions/
          ├── DimCustomer.pq
          └── ApiBaseUrl.pq
```

### Format C: JSON or Raw XML
Standard JSON (`.json`) or 1:1 pretty-printed Power Query Mashup XML (`.xml`).

---

## 4. Usage Guide

### 1. Store Copied Queries with Metadata
After copying queries in Power BI Desktop or Excel:
```bash
# Save to clean, human-readable YAML
python3 standalone_pq_clip.py save my_queries.yaml

# Or save to JSON
python3 standalone_pq_clip.py save my_queries.json

# Or save as a directory of .pq files organized by query groups
python3 standalone_pq_clip.py save --folder ./my_queries_dir
```

*On Windows PowerShell (no Python required):*
```powershell
.\pq-clip.ps1 save -Output "my_queries.json"
```

---

### 2. Put Stored Queries Back on the Clipboard (Paste-Ready)
Inject stored queries back into the OS clipboard:
```bash
# From YAML, JSON, or XML:
python3 standalone_pq_clip.py copy my_queries.yaml

# Or from a folder of .pq files:
python3 standalone_pq_clip.py copy ./my_queries_dir
```

*On Windows PowerShell:*
```powershell
.\pq-clip.ps1 copy -Input "my_queries.json"
```

Now switch to Power BI Desktop, Excel, or Power Query Online and press **Ctrl+V** (or **Cmd+V** on Mac). All queries, parameters, and group folders will appear instantly!

---

### 3. Convert Raw M Code into Paste-Ready Query Objects
If you have plain M code in an IDE, text file, or copied on your clipboard:

#### A. Direct Conversion to Clipboard (Instant Paste)
```bash
# From an existing .pq file:
python3 standalone_pq_clip.py scaffold my_code.pq --name "CleanSales" --group "Facts" --copy

# Or directly from plain text currently on the clipboard:
python3 standalone_pq_clip.py scaffold --clipboard --name "ApiData" --group "Staging" --copy
```

#### B. Generate Editable Metadata Skeleton File
```bash
python3 standalone_pq_clip.py scaffold my_code.pq --name "FactSales" --group "Core Models" -o skeleton.yaml
```
You can then edit `skeleton.yaml` to adjust names, folders, or parameters, and run `copy` when ready.

#### C. Multi-Query Support in Pure M Code
The scaffolder automatically detects and splits multi-query M code using:
1. **Section syntax**:
   ```powerquery
   section Section1;
   shared Customers = let ... in ...;
   shared Orders = let ... in ...;
   ```
2. **Comment annotations**:
   ```powerquery
   // @Query: DimCustomer [group=Dimensions] [load=true]
   let ... in ...

   // @Query: ApiUrl [group=Parameters] [param=true]
   "https://api.domain.com" meta [IsParameterQuery=true, Type="Text"]
   ```

---

### 4. Inspect Clipboard
Check if the clipboard currently contains paste-ready Power Query data:
```bash
python3 standalone_pq_clip.py inspect
```
Output:
```
📋 System Clipboard Formats Available:
  • Microsoft Mashup Format
  • com.microsoft.mashup-format
  • public.utf8-plain-text

✅ 'Microsoft Mashup Format' Detected! Paste-Ready in Power Query.
   Client:      PBIDesktop
   Version:     2.128.0.0
   Culture:     en-US
   SafeCombine: True

📁 Queries & Groups (2 total queries):
  📁 [Data Warehouse]
      📁 [Dimensions]
          📄 DimCustomer
          📄 ApiBaseUrl [Param, LoadDisabled]
```

---

## 5. Verification & Testing

Run the included automated test suite:
```bash
python3 -m unittest pq_clipboard/test_suite.py
```
Checks:
- XML roundtrip parsing and generation
- Pure-Python zero-dependency YAML serialization and parsing
- Parameter query heuristics and metadata detection
- M section syntax and commented header extraction
- Folder export and import
- Native OS clipboard read and write
