# Export kitified drifter CSV

Macro: [Skycode - export kitified drifter csv.bas](<../../../vba scripts/Skycode - export kitified drifter csv.bas>).
For PDM BOM details, see [solidworks-pdm-bom-export](../../solidworks-pdm-bom-export/SKILL.md).

## Run

Import the module into SOLIDWORKS VBA or an Access host with references to the SOLIDWORKS and SOLIDWORKS PDM type libraries. Run `ExportKitifiedDrifterCsv` with the saved production drifter or the kitified combined root active in SOLIDWORKS. For the latter, the macro reads the original source path from the run folder's `run.txt` and checks that it matches the active root.

Choose a local output folder when prompted. The macro writes `<drifter part number>.csv` there and reports the result. It refuses to overwrite an existing file or write into a PDM vault. Cancelling the folder picker writes nothing.

`ExportDrifterBomToFolder(sourcePath, outputFolder)` provides a noninteractive entry point for a production source path and an existing local output folder. It raises errors to its caller.

## PDM and output

The source is resolved to the matching PDM drifter using the same filename and sibling `11-ROCK DRILL CADS` / `12-KITS` convention as Kitify. A local source must match exactly one auto-login vault result. The macro reads the computed as-built `Default` BOM for that drifter and every SLDASM in its own PDM `12-KITS` folder. It does not open, save, or check out PDM models.

The CSV has the Partlink 18-column header, UTF-8 BOM, and CRLF line endings. If the PDM layout omits `G.P.N`, it is added as an empty column. The drifter rows come first, followed by every kit's root and children; each kit retains its native PDM levels. Any missing kit export, mismatched root, malformed CSV, or unexpected column stops the export instead of producing a partial merged file.
