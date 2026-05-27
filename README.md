# Remove Duplicates Utility

Configuration based Excel utility that reads one `.xlsx` input file, finds duplicate values from the configured `File name` column, and writes the complete duplicate rows to a worksheet named `Duplicates` in the same workbook.

## Files

- `RemoveDuplicates.exe` - executable generated after publish/build.
- `Config_Remove_Duplicates.xml` - configuration file to update for each client/demo run.
- Input Excel file - workbook that contains the source data.

## XML Configuration

Update `Config_Remove_Duplicates.xml` before running:

| XML field | What to update |
| --- | --- |
| `InputFilePath` | Full Excel path, for example `C:\ClientData\Input.xlsx`. Relative paths are also supported. |
| `InputSheetName` | Exact source sheet name. Leave blank to read the first sheet. |
| `HeaderRowNumber` | Header row number where the `File name` column is available. Usually `1`. |
| `FileNameColumnName` | Header name to search. Default is `File name`. |
| `DuplicateSheetName` | Output sheet name. Keep as `Duplicates` for your requirement. |
| `CompareWithoutExtension` | `false` means `abc.pdf` and `abc.docx` are different. `true` means both are treated as duplicate name `abc`. |
| `BackupBeforeUpdate` | Keep `true` for production. It creates a timestamped backup before updating the same file. |
| `PauseOnExit` | Keep `true` when running by double-click so the console stays open. Use `false` for scheduler/batch runs. |
| `LogFilePrefix` | Log file prefix. The log is created in the same folder as the input Excel file. |
| `AllowedExtensions` | Leave empty to process all files. Add `<Extension>.pdf</Extension>` etc. to process only selected extensions. |

## Run Steps

1. Put `RemoveDuplicates.exe`, `Config_Remove_Duplicates.xml`, and the input Excel file in your utility folder.
2. Open `Config_Remove_Duplicates.xml`.
3. Set `InputFilePath` to the client/demo Excel file path.
4. Confirm the source sheet and column settings.
5. Run `RemoveDuplicates.exe`.
6. Open the same Excel file and check the `Duplicates` sheet.
7. Check the log file in the input Excel folder. Example: `RemoveDuplicates_Log_20260527_153000.txt`.

## Behavior

- The utility reads every row below the configured header row.
- It extracts only the file name if the column contains a full path.
- Matching is case-insensitive.
- Blank file names are ignored.
- If `Duplicates` already exists, it is deleted and recreated on each run.
- Entire source rows are copied to the `Duplicates` sheet, including the header row.
- The console remains open after execution when `PauseOnExit` is `true`.
- A timestamped log file is written to the input Excel folder.

## Production Suggestion

Keep `BackupBeforeUpdate` as `true`. The requirement says to update the same input file, but backup gives you a safe rollback point for customer production data.
