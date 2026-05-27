# Remove Duplicates Utility

Configuration based Excel utility that reads one `.xlsx` input file, finds duplicate values from the configured `File name` column, and writes the complete duplicate rows to a configured output workbook.

## Files

- `RemoveDuplicates.exe` - executable generated after publish/build.
- `Config_Remove_Duplicates.xml` - configuration file to update for each client/demo run.
- Input Excel file - workbook that contains the source data.

## XML Configuration

Update `Config_Remove_Duplicates.xml` before running:

| XML field | What to update |
| --- | --- |
| `InputFilePath` | Full Excel path, for example `C:\ClientData\Input.xlsx`. Relative paths are also supported. |
| `OutputMode` | `SeparateOutputFile` writes duplicates to another workbook. `SameInputFile` writes into the input workbook. |
| `OutputFilePath` | Output Excel path. Use `{extension}` when `CreateOutputFilePerExtension` is `true`. |
| `CreateOutputFilePerExtension` | `true` creates one output workbook for each extension that has duplicates. |
| `InputSheetName` | Exact source sheet name. Leave blank to read the first sheet. |
| `HeaderRowNumber` | Header row number where the `File name` column is available. Usually `1`. |
| `FileNameColumnName` | Header name to search. Default is `File name`. |
| `ExtensionColumnName` | Header name for extension column, for example `Extension`. Leave blank if `FileNameColumnName` already contains `.sldprt`. |
| `DuplicateSheetName` | Output sheet name. Keep as `Duplicates` for your requirement. |
| `CompareWithoutExtension` | `false` means `abc.pdf` and `abc.docx` are different. `true` means both are treated as duplicate name `abc`. |
| `DuplicateMatchMode` | Recommended value is `FileNameAndExtension` when using `AllowedExtensions`. |
| `BackupBeforeUpdate` | Keep `true` for production. It creates a timestamped backup before updating the same file. |
| `PauseOnExit` | Keep `true` when running by double-click so the console stays open. Use `false` for scheduler/batch runs. |
| `LogFilePrefix` | Log file prefix. The log is created in the same folder as the input Excel file. |
| `AllowedExtensions` | Leave empty to process all files. Add `<Extension>.pdf</Extension>` etc. to process only selected extensions. |

## Duplicate Match Modes

Use `DuplicateMatchMode` to decide how duplicate file names are identified:

| Mode | Meaning | Example result |
| --- | --- | --- |
| `FullFileName` | Compare the full file name from the Excel cell after path removal. | `abc.sldprt` duplicates only with `abc.sldprt`. |
| `FileNameOnly` | Ignore extension while comparing. | `abc.sldprt` and `abc.sldasm` are duplicates. |
| `FileNameAndExtension` | Compare base file name plus normalized extension. Best when extension filter is used. | `abc.sldprt` and `abc.SLDPRT` are duplicates, but `abc.sldasm` is separate. |

When `AllowedExtensions` contains one or more extensions, the utility always compares using file name + extension so different extensions are not mixed.

For your SolidWorks part requirement, use:

```xml
<DuplicateMatchMode>FileNameAndExtension</DuplicateMatchMode>
<AllowedExtensions>
  <Extension>.sldprt</Extension>
</AllowedExtensions>
```

## Run Steps

1. Put `RemoveDuplicates.exe`, `Config_Remove_Duplicates.xml`, and the input Excel file in your utility folder.
2. Open the `Config_Remove_Duplicates.xml` that is in the same folder as `RemoveDuplicates.exe`.
3. Set `InputFilePath` to the client/demo Excel file path.
4. Confirm the source sheet and column settings.
5. Run `RemoveDuplicates.exe`.
6. Open the same Excel file and check the `Duplicates` sheet.
7. Check the log file in the input Excel folder. Example: `RemoveDuplicates_Log_20260527_153000.txt`.

## Stepwise Config Example For `.sldprt`

1. Set the input Excel path:

```xml
<InputFilePath>C:\CADProps\Removed_Invalid_2D.xlsx</InputFilePath>
```

2. Set output to separate Excel files per extension:

```xml
<OutputMode>SeparateOutputFile</OutputMode>
<OutputFilePath>C:\CADProps\Removed_Invalid_2D_{extension}_Duplicates.xlsx</OutputFilePath>
<CreateOutputFilePerExtension>true</CreateOutputFilePerExtension>
```

The `{extension}` token is replaced automatically. For example:

- `.sldprt` -> `Removed_Invalid_2D_sldprt_Duplicates.xlsx`
- `.slddrw` -> `Removed_Invalid_2D_slddrw_Duplicates.xlsx`
- `.sldasm` -> `Removed_Invalid_2D_sldasm_Duplicates.xlsx`

3. Set the source sheet. Leave blank if data is in the first sheet:

```xml
<InputSheetName></InputSheetName>
```

4. Set the exact file name column header:

```xml
<FileNameColumnName>File Name</FileNameColumnName>
```

5. If extension is in a separate Excel column, set that header name:

```xml
<ExtensionColumnName>Extension</ExtensionColumnName>
```

For your earlier/all-extension functionality where file name already contains extension like `Sujith.sldprt`, leave it blank:

```xml
<ExtensionColumnName></ExtensionColumnName>
```

6. Set the output duplicate sheet name:

```xml
<DuplicateSheetName>Duplicate_Part</DuplicateSheetName>
```

7. Set duplicate matching for same name and same extension:

```xml
<DuplicateMatchMode>FileNameAndExtension</DuplicateMatchMode>
```

8. Set the extensions you want to process:

```xml
<AllowedExtensions>
  <Extension>.sldprt</Extension>
  <Extension>.slddrw</Extension>
  <Extension>.sldasm</Extension>
</AllowedExtensions>
```

9. Run `RemoveDuplicates.exe`.

10. Open the configured output Excel file and check `Duplicate_Part`.

11. Open the log file in the input folder and confirm:

```text
Output mode: SeparateOutputFile
Output file: C:\CADProps\Removed_Invalid_2D_{extension}_Duplicates.xlsx
Create output file per extension: True
Extension column: Extension
Extension filter: .sldasm, .slddrw, .sldprt
Duplicate match mode: FileNameAndExtension
Extension filter is active; duplicate comparison will include extension.
Included extension summary: .sldprt=...
Duplicate summary: ...
```

The log will also show each output file created:

```text
Extension output created: .sldprt -> C:\CADProps\Removed_Invalid_2D_sldprt_Duplicates.xlsx
Extension output created: .slddrw -> C:\CADProps\Removed_Invalid_2D_slddrw_Duplicates.xlsx
```

## Example

If Excel has:

| File Name | Extension |
| --- | --- |
| Sujith | .sldprt |
| Sujith | .SLDPRT |
| Sujith | .sldasm |

With this config:

```xml
<FileNameColumnName>File Name</FileNameColumnName>
<ExtensionColumnName>Extension</ExtensionColumnName>
<DuplicateMatchMode>FileNameAndExtension</DuplicateMatchMode>
<AllowedExtensions>
  <Extension>.sldprt</Extension>
</AllowedExtensions>
```

Only the two `.sldprt` rows are printed in the separate output file. Rows with the same base name under `.sldasm` or `.slddrw` are ignored when the filter is `.sldprt`.

## Behavior

- The utility reads every row below the configured header row.
- It extracts only the file name if the column contains a full path.
- It can read extension from the file name itself or from a configured extension column.
- Matching is case-insensitive.
- Blank file names are ignored.
- If the duplicate sheet already exists in the target workbook, it is deleted and recreated on each run.
- Entire source rows are copied to the `Duplicates` sheet, including the header row.
- With `SeparateOutputFile`, the input workbook is only read and is not saved/modified.
- With `CreateOutputFilePerExtension`, only extensions that have duplicate rows create output files.
- The console remains open after execution when `PauseOnExit` is `true`.
- A timestamped log file is written to the input Excel folder.
- The log shows the active extension filter, skipped extension rows, and included extension counts.
- The log also shows the active duplicate match mode and top duplicate groups.

## Production Suggestion

Use `SeparateOutputFile` for production/customer demo data so the input file remains unchanged. Keep `BackupBeforeUpdate` as `true` if you choose `SameInputFile`.
