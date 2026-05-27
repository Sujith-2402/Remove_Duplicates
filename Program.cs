using System.Globalization;
using System.Xml.Linq;
using ClosedXML.Excel;

internal static class Program
{
    private const string DefaultConfigFileName = "Config_Remove_Duplicates.xml";

    private static int Main(string[] args)
    {
        RunLogger? logger = null;
        var pauseOnExit = true;

        try
        {
            var configPath = ResolveConfigPath(args);
            var config = UtilityConfig.Load(configPath);
            pauseOnExit = config.PauseOnExit;
            logger = RunLogger.Create(config.InputFilePath, config.LogFilePrefix);

            logger.Info("Remove Duplicates utility started.");
            logger.Info($"Config file: {configPath}");
            logger.Info($"Input file : {config.InputFilePath}");
            logger.Info($"Output mode: {config.OutputMode}");
            logger.Info($"Output file: {config.OutputFilePath}");
            logger.Info($"Create output file per extension: {config.CreateOutputFilePerExtension}");
            logger.Info($"Log file   : {logger.LogFilePath}");
            logger.Info($"Extension filter: {config.FormatAllowedExtensions()}");
            logger.Info($"Duplicate match mode: {config.DuplicateMatchMode}");
            logger.Info(config.AllowedExtensions.Count > 0
                ? "Extension filter is active; duplicate comparison will include extension."
                : "Extension filter is not active; duplicate comparison will use DuplicateMatchMode.");
            logger.Info($"Compare without extension: {config.CompareWithoutExtension}");

            var duplicateCount = ProcessWorkbook(config, logger);

            logger.Info($"Completed. Duplicate rows written: {duplicateCount}");
            logger.Info($"Output file created/updated: {config.OutputFilePath}");
            return 0;
        }
        catch (Exception ex)
        {
            logger ??= RunLogger.Create(AppContext.BaseDirectory, "RemoveDuplicates_Log");
            logger.Error("Failed to process duplicate rows.");
            logger.Error(ex.Message);
            logger.Error(ex.ToString(), writeToConsole: false);
            return 1;
        }
        finally
        {
            logger?.Info("Utility finished.");
            var logFilePath = logger?.LogFilePath;
            logger?.Dispose();

            if (pauseOnExit && !Console.IsInputRedirected)
            {
                Console.WriteLine();
                if (!string.IsNullOrWhiteSpace(logFilePath))
                {
                    Console.WriteLine($"Log saved at: {logFilePath}");
                }

                Console.WriteLine("Press any key to close...");
                Console.ReadKey(intercept: true);
            }
        }
    }

    private static string ResolveConfigPath(string[] args)
    {
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            return Path.GetFullPath(args[0]);
        }

        var currentDirectoryConfig = Path.GetFullPath(DefaultConfigFileName);
        if (File.Exists(currentDirectoryConfig))
        {
            return currentDirectoryConfig;
        }

        return Path.Combine(AppContext.BaseDirectory, DefaultConfigFileName);
    }

    private static int ProcessWorkbook(UtilityConfig config, RunLogger logger)
    {
        if (!File.Exists(config.InputFilePath))
        {
            throw new FileNotFoundException("Input Excel file was not found.", config.InputFilePath);
        }

        if (config.OutputMode == OutputMode.SameInputFile && config.BackupBeforeUpdate)
        {
            CreateBackup(config.InputFilePath, logger);
        }

        using var workbook = new XLWorkbook(config.InputFilePath);
        var inputSheet = ResolveInputWorksheet(workbook, config.InputSheetName);
        var usedRange = inputSheet.RangeUsed();

        if (usedRange is null)
        {
            throw new InvalidOperationException("Input sheet does not contain any data.");
        }

        var headerRow = inputSheet.Row(config.HeaderRowNumber);
        var fileNameColumnNumber = ResolveColumnNumber(headerRow, config.FileNameColumnName, config.HeaderRowNumber);
        var extensionColumnNumber = ResolveOptionalColumnNumber(headerRow, config.ExtensionColumnName, config.HeaderRowNumber);
        var lastRowNumber = usedRange.LastRow().RowNumber();
        var lastColumnNumber = usedRange.LastColumn().ColumnNumber();
        logger.Info($"Input sheet: {inputSheet.Name}");
        logger.Info($"Header row : {config.HeaderRowNumber}");
        logger.Info($"File column: {config.FileNameColumnName} (column {fileNameColumnNumber})");
        logger.Info(extensionColumnNumber is null
            ? "Extension column: not configured; extension will be read from file name only."
            : $"Extension column: {config.ExtensionColumnName} (column {extensionColumnNumber})");
        logger.Info($"Rows found : {Math.Max(0, lastRowNumber - config.HeaderRowNumber)}");

        var fileRows = new List<FileRowInfo>();
        var skippedBlankFileNameCount = 0;
        var skippedExtensionCount = 0;
        for (var rowNumber = config.HeaderRowNumber + 1; rowNumber <= lastRowNumber; rowNumber++)
        {
            var fileNameValue = inputSheet.Cell(rowNumber, fileNameColumnNumber).GetFormattedString();
            var extensionValue = extensionColumnNumber is null
                ? string.Empty
                : inputSheet.Cell(rowNumber, extensionColumnNumber.Value).GetFormattedString();
            var fileRowInfo = DuplicateKey.Create(fileNameValue, extensionValue, config, rowNumber);

            if (fileRowInfo.Status == FileRowStatus.BlankFileName)
            {
                skippedBlankFileNameCount++;
                continue;
            }

            if (fileRowInfo.Status == FileRowStatus.ExtensionNotAllowed)
            {
                skippedExtensionCount++;
                continue;
            }

            fileRows.Add(fileRowInfo);
        }

        var extensionSummary = fileRows
            .GroupBy(row => string.IsNullOrWhiteSpace(row.Extension) ? "(no extension)" : row.Extension, StringComparer.OrdinalIgnoreCase)
            .OrderByDescending(group => group.Count())
            .ThenBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
            .Take(10)
            .Select(group => $"{group.Key}={group.Count()}");

        var duplicateKeys = fileRows
            .GroupBy(row => row.DuplicateKey, StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Count() >= 2)
            .Select(group => group.Key)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var duplicateFileRows = fileRows
            .Where(row => duplicateKeys.Contains(row.DuplicateKey))
            .ToList();
        var duplicateSummary = duplicateFileRows
            .GroupBy(row => row.DuplicateKey, StringComparer.OrdinalIgnoreCase)
            .OrderByDescending(group => group.Count())
            .ThenBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
            .Take(20)
            .Select(group => $"{group.Key}={group.Count()}");

        logger.Info($"Valid file name rows checked: {fileRows.Count}");
        logger.Info($"Rows skipped because file name is blank: {skippedBlankFileNameCount}");
        logger.Info($"Rows skipped by extension filter: {skippedExtensionCount}");
        logger.Info($"Included extension summary: {string.Join(", ", extensionSummary)}");
        logger.Info($"Duplicate file names found : {duplicateKeys.Count}");
        logger.Info($"Duplicate summary: {string.Join(", ", duplicateSummary)}");

        if (config.CreateOutputFilePerExtension)
        {
            WriteDuplicateRowsPerExtension(inputSheet, config, logger, lastColumnNumber, duplicateFileRows);
        }
        else
        {
            using var outputWorkbook = config.OutputMode == OutputMode.SameInputFile
                ? workbook
                : new XLWorkbook();

            CopyDuplicateRowsToWorkbook(
                inputSheet,
                outputWorkbook,
                config.DuplicateSheetName,
                config.HeaderRowNumber,
                lastColumnNumber,
                duplicateFileRows.Select(row => row.RowNumber));

            SaveOutputWorkbook(config.OutputFilePath, outputWorkbook, logger);
            logger.Info($"Duplicate sheet created: {config.DuplicateSheetName}");
        }

        return duplicateFileRows.Count;
    }

    private static void WriteDuplicateRowsPerExtension(
        IXLWorksheet inputSheet,
        UtilityConfig config,
        RunLogger logger,
        int lastColumnNumber,
        IReadOnlyCollection<FileRowInfo> duplicateFileRows)
    {
        var rowsByExtension = duplicateFileRows
            .GroupBy(row => string.IsNullOrWhiteSpace(row.Extension) ? "no_extension" : row.Extension, StringComparer.OrdinalIgnoreCase)
            .OrderBy(group => group.Key, StringComparer.OrdinalIgnoreCase);

        foreach (var extensionGroup in rowsByExtension)
        {
            var outputFilePath = config.GetOutputFilePathForExtension(extensionGroup.Key);
            using var outputWorkbook = new XLWorkbook();

            CopyDuplicateRowsToWorkbook(
                inputSheet,
                outputWorkbook,
                config.DuplicateSheetName,
                config.HeaderRowNumber,
                lastColumnNumber,
                extensionGroup.Select(row => row.RowNumber));

            SaveOutputWorkbook(outputFilePath, outputWorkbook, logger);
            logger.Info($"Extension output created: {extensionGroup.Key} -> {outputFilePath} ({extensionGroup.Count()} rows)");
        }

        if (duplicateFileRows.Count == 0)
        {
            logger.Info("No duplicate rows found; no per-extension output files were created.");
        }
    }

    private static void CopyDuplicateRowsToWorkbook(
        IXLWorksheet inputSheet,
        XLWorkbook outputWorkbook,
        string duplicateSheetName,
        int headerRowNumber,
        int lastColumnNumber,
        IEnumerable<int> sourceRowNumbers)
    {
        ReplaceDuplicatesWorksheet(outputWorkbook, duplicateSheetName);
        var duplicateSheet = outputWorkbook.Worksheets.Add(duplicateSheetName);

        CopyRow(inputSheet, duplicateSheet, headerRowNumber, 1, lastColumnNumber);

        var outputRowNumber = 2;
        foreach (var sourceRowNumber in sourceRowNumbers)
        {
            CopyRow(inputSheet, duplicateSheet, sourceRowNumber, outputRowNumber, lastColumnNumber);
            outputRowNumber++;
        }

        duplicateSheet.Columns(1, lastColumnNumber).AdjustToContents();
    }

    private static void SaveOutputWorkbook(string outputFilePath, XLWorkbook outputWorkbook, RunLogger logger)
    {
        var outputDirectory = Path.GetDirectoryName(outputFilePath);
        if (!string.IsNullOrWhiteSpace(outputDirectory))
        {
            Directory.CreateDirectory(outputDirectory);
        }

        if (File.Exists(outputFilePath))
        {
            logger.Info($"Existing output file will be replaced: {outputFilePath}");
        }

        outputWorkbook.SaveAs(outputFilePath);
    }

    private static IXLWorksheet ResolveInputWorksheet(XLWorkbook workbook, string? sheetName)
    {
        if (!string.IsNullOrWhiteSpace(sheetName))
        {
            if (workbook.Worksheets.TryGetWorksheet(sheetName, out var configuredSheet))
            {
                return configuredSheet;
            }

            throw new InvalidOperationException($"Input sheet '{sheetName}' was not found.");
        }

        return workbook.Worksheets.First();
    }

    private static int ResolveColumnNumber(IXLRow headerRow, string columnName, int headerRowNumber)
    {
        var headerCell = headerRow.CellsUsed()
            .FirstOrDefault(cell => string.Equals(
                cell.GetFormattedString().Trim(),
                columnName,
                StringComparison.OrdinalIgnoreCase));

        if (headerCell is null)
        {
            throw new InvalidOperationException(
                $"Column '{columnName}' was not found in header row {headerRowNumber}.");
        }

        return headerCell.Address.ColumnNumber;
    }

    private static int? ResolveOptionalColumnNumber(IXLRow headerRow, string? columnName, int headerRowNumber)
    {
        if (string.IsNullOrWhiteSpace(columnName))
        {
            return null;
        }

        var headerCell = headerRow.CellsUsed()
            .FirstOrDefault(cell => string.Equals(
                cell.GetFormattedString().Trim(),
                columnName,
                StringComparison.OrdinalIgnoreCase));

        if (headerCell is null)
        {
            throw new InvalidOperationException(
                $"Configured extension column '{columnName}' was not found in header row {headerRowNumber}. Leave ExtensionColumnName blank if the file name column already contains extensions.");
        }

        return headerCell.Address.ColumnNumber;
    }

    private static void ReplaceDuplicatesWorksheet(XLWorkbook workbook, string duplicateSheetName)
    {
        if (workbook.Worksheets.TryGetWorksheet(duplicateSheetName, out var existingSheet))
        {
            existingSheet.Delete();
        }
    }

    private static void CopyRow(
        IXLWorksheet sourceSheet,
        IXLWorksheet destinationSheet,
        int sourceRowNumber,
        int destinationRowNumber,
        int lastColumnNumber)
    {
        var sourceRange = sourceSheet.Range(sourceRowNumber, 1, sourceRowNumber, lastColumnNumber);
        var destinationCell = destinationSheet.Cell(destinationRowNumber, 1);
        sourceRange.CopyTo(destinationCell);
    }

    private static void CreateBackup(string inputFilePath, RunLogger logger)
    {
        var backupPath = Path.Combine(
            Path.GetDirectoryName(inputFilePath) ?? string.Empty,
            $"{Path.GetFileNameWithoutExtension(inputFilePath)}_backup_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(inputFilePath)}");

        File.Copy(inputFilePath, backupPath, overwrite: false);
        logger.Info($"Backup created: {backupPath}");
    }

    private sealed record FileRowInfo(int RowNumber, string DuplicateKey, string Extension, FileRowStatus Status);

    private enum FileRowStatus
    {
        Included,
        BlankFileName,
        ExtensionNotAllowed
    }

    private sealed class UtilityConfig
    {
        public required string InputFilePath { get; init; }

        public required string OutputFilePath { get; init; }

        public OutputMode OutputMode { get; init; } = OutputMode.SameInputFile;

        public bool CreateOutputFilePerExtension { get; init; }

        public string? InputSheetName { get; init; }

        public int HeaderRowNumber { get; init; } = 1;

        public string FileNameColumnName { get; init; } = "File name";

        public string? ExtensionColumnName { get; init; }

        public string DuplicateSheetName { get; init; } = "Duplicates";

        public bool CompareWithoutExtension { get; init; }

        public DuplicateMatchMode DuplicateMatchMode { get; init; } = DuplicateMatchMode.FullFileName;

        public bool BackupBeforeUpdate { get; init; } = true;

        public bool PauseOnExit { get; init; } = true;

        public string LogFilePrefix { get; init; } = "RemoveDuplicates_Log";

        public IReadOnlySet<string> AllowedExtensions { get; init; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public string FormatAllowedExtensions()
        {
            return AllowedExtensions.Count == 0
                ? "All extensions"
                : string.Join(", ", AllowedExtensions.OrderBy(extension => extension, StringComparer.OrdinalIgnoreCase));
        }

        public string GetOutputFilePathForExtension(string extension)
        {
            var extensionName = NormalizeExtensionNameForFilePath(extension);

            if (OutputFilePath.Contains("{extension}", StringComparison.OrdinalIgnoreCase))
            {
                return ReplaceIgnoreCase(OutputFilePath, "{extension}", extensionName);
            }

            var outputDirectory = Path.GetDirectoryName(OutputFilePath) ?? string.Empty;
            var outputName = Path.GetFileNameWithoutExtension(OutputFilePath);
            var outputExtension = Path.GetExtension(OutputFilePath);

            if (string.IsNullOrWhiteSpace(outputExtension))
            {
                outputExtension = ".xlsx";
            }

            return Path.Combine(outputDirectory, $"{outputName}_{extensionName}{outputExtension}");
        }

        public static UtilityConfig Load(string configPath)
        {
            if (!File.Exists(configPath))
            {
                throw new FileNotFoundException("Configuration XML file was not found.", configPath);
            }

            var configDirectory = Path.GetDirectoryName(Path.GetFullPath(configPath)) ?? Directory.GetCurrentDirectory();
            var document = XDocument.Load(configPath);
            var root = document.Root ?? throw new InvalidOperationException("Configuration XML root is missing.");

            var inputFilePath = ReadRequiredElement(root, "InputFilePath");
            var resolvedInputFilePath = Path.IsPathRooted(inputFilePath)
                ? inputFilePath
                : Path.GetFullPath(Path.Combine(configDirectory, inputFilePath));

            var compareWithoutExtension = ReadOptionalBool(root, "CompareWithoutExtension", defaultValue: false);
            var duplicateMatchMode = ReadDuplicateMatchMode(root, compareWithoutExtension);
            var outputMode = ReadOutputMode(root);
            var outputFilePath = ResolveOutputFilePath(root, configDirectory, resolvedInputFilePath, outputMode);

            return new UtilityConfig
            {
                InputFilePath = resolvedInputFilePath,
                OutputFilePath = outputFilePath,
                OutputMode = outputMode,
                CreateOutputFilePerExtension = ReadOptionalBool(root, "CreateOutputFilePerExtension", defaultValue: false),
                InputSheetName = ReadOptionalElement(root, "InputSheetName"),
                HeaderRowNumber = ReadOptionalInt(root, "HeaderRowNumber", defaultValue: 1),
                FileNameColumnName = ReadOptionalElement(root, "FileNameColumnName") ?? "File name",
                ExtensionColumnName = ReadOptionalElement(root, "ExtensionColumnName"),
                DuplicateSheetName = ReadOptionalElement(root, "DuplicateSheetName") ?? "Duplicates",
                CompareWithoutExtension = compareWithoutExtension,
                DuplicateMatchMode = duplicateMatchMode,
                BackupBeforeUpdate = ReadOptionalBool(root, "BackupBeforeUpdate", defaultValue: true),
                PauseOnExit = ReadOptionalBool(root, "PauseOnExit", defaultValue: true),
                LogFilePrefix = ReadOptionalElement(root, "LogFilePrefix") ?? "RemoveDuplicates_Log",
                AllowedExtensions = ReadAllowedExtensions(root)
            };
        }

        private static string ReadRequiredElement(XElement root, string elementName)
        {
            var value = ReadOptionalElement(root, elementName);
            if (string.IsNullOrWhiteSpace(value))
            {
                throw new InvalidOperationException($"Configuration value '{elementName}' is required.");
            }

            return value;
        }

        private static string? ReadOptionalElement(XElement root, string elementName)
        {
            var value = root.Element(elementName)?.Value.Trim();
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }

        private static int ReadOptionalInt(XElement root, string elementName, int defaultValue)
        {
            var value = ReadOptionalElement(root, elementName);
            if (value is null)
            {
                return defaultValue;
            }

            return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var parsedValue) && parsedValue > 0
                ? parsedValue
                : throw new InvalidOperationException($"Configuration value '{elementName}' must be a positive number.");
        }

        private static bool ReadOptionalBool(XElement root, string elementName, bool defaultValue)
        {
            var value = ReadOptionalElement(root, elementName);
            if (value is null)
            {
                return defaultValue;
            }

            return bool.TryParse(value, out var parsedValue)
                ? parsedValue
                : throw new InvalidOperationException($"Configuration value '{elementName}' must be true or false.");
        }

        private static DuplicateMatchMode ReadDuplicateMatchMode(XElement root, bool compareWithoutExtension)
        {
            var configuredValue = ReadOptionalElement(root, "DuplicateMatchMode");
            if (configuredValue is null)
            {
                return compareWithoutExtension
                    ? DuplicateMatchMode.FileNameOnly
                    : DuplicateMatchMode.FullFileName;
            }

            return Enum.TryParse<DuplicateMatchMode>(configuredValue, ignoreCase: true, out var matchMode)
                ? matchMode
                : throw new InvalidOperationException(
                    "Configuration value 'DuplicateMatchMode' must be FullFileName, FileNameOnly, or FileNameAndExtension.");
        }

        private static OutputMode ReadOutputMode(XElement root)
        {
            var configuredValue = ReadOptionalElement(root, "OutputMode");
            if (configuredValue is null)
            {
                return OutputMode.SameInputFile;
            }

            return Enum.TryParse<OutputMode>(configuredValue, ignoreCase: true, out var outputMode)
                ? outputMode
                : throw new InvalidOperationException(
                    "Configuration value 'OutputMode' must be SameInputFile or SeparateOutputFile.");
        }

        private static string ResolveOutputFilePath(
            XElement root,
            string configDirectory,
            string inputFilePath,
            OutputMode outputMode)
        {
            if (outputMode == OutputMode.SameInputFile)
            {
                return inputFilePath;
            }

            var configuredOutputPath = ReadOptionalElement(root, "OutputFilePath");
            var outputFilePath = string.IsNullOrWhiteSpace(configuredOutputPath)
                ? BuildDefaultOutputFilePath(inputFilePath)
                : configuredOutputPath;

            var resolvedOutputFilePath = Path.IsPathRooted(outputFilePath)
                ? outputFilePath
                : Path.GetFullPath(Path.Combine(configDirectory, outputFilePath));

            if (string.Equals(resolvedOutputFilePath, inputFilePath, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("OutputFilePath must be different from InputFilePath when OutputMode is SeparateOutputFile.");
            }

            return resolvedOutputFilePath;
        }

        private static string BuildDefaultOutputFilePath(string inputFilePath)
        {
            var inputDirectory = Path.GetDirectoryName(inputFilePath) ?? AppContext.BaseDirectory;
            var inputNameWithoutExtension = Path.GetFileNameWithoutExtension(inputFilePath);
            return Path.Combine(inputDirectory, $"{inputNameWithoutExtension}_Duplicates.xlsx");
        }

        private static string NormalizeExtensionNameForFilePath(string extension)
        {
            var extensionName = extension.Trim().TrimStart('.');
            if (string.IsNullOrWhiteSpace(extensionName))
            {
                extensionName = "no_extension";
            }

            var invalidFileNameChars = Path.GetInvalidFileNameChars();
            foreach (var invalidChar in invalidFileNameChars)
            {
                extensionName = extensionName.Replace(invalidChar, '_');
            }

            return extensionName.ToLowerInvariant();
        }

        private static string ReplaceIgnoreCase(string value, string oldValue, string newValue)
        {
            var comparison = StringComparison.OrdinalIgnoreCase;
            var index = value.IndexOf(oldValue, comparison);
            while (index >= 0)
            {
                value = string.Concat(value.AsSpan(0, index), newValue, value.AsSpan(index + oldValue.Length));
                index = value.IndexOf(oldValue, index + newValue.Length, comparison);
            }

            return value;
        }

        private static IReadOnlySet<string> ReadAllowedExtensions(XElement root)
        {
            return root.Element("AllowedExtensions")
                ?.Elements("Extension")
                .Select(extension => NormalizeExtension(extension.Value))
                .Where(extension => !string.IsNullOrWhiteSpace(extension))
                .ToHashSet(StringComparer.OrdinalIgnoreCase)
                ?? new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        }
    }

    private static class DuplicateKey
    {
        public static FileRowInfo Create(string rawFileName, string rawExtension, UtilityConfig config, int rowNumber)
        {
            if (string.IsNullOrWhiteSpace(rawFileName))
            {
                return new FileRowInfo(rowNumber, string.Empty, string.Empty, FileRowStatus.BlankFileName);
            }

            var fileName = ExtractFileName(rawFileName);
            var extensionFromFileName = NormalizeExtension(Path.GetExtension(fileName));
            var extensionFromColumn = NormalizeExtension(rawExtension);
            var extension = string.IsNullOrWhiteSpace(extensionFromFileName)
                ? extensionFromColumn
                : extensionFromFileName;

            if (config.AllowedExtensions.Count > 0 && !config.AllowedExtensions.Contains(extension))
            {
                return new FileRowInfo(rowNumber, string.Empty, extension, FileRowStatus.ExtensionNotAllowed);
            }

            var key = BuildDuplicateKey(fileName, extension, config);

            if (string.IsNullOrWhiteSpace(key))
            {
                return new FileRowInfo(rowNumber, string.Empty, extension, FileRowStatus.BlankFileName);
            }

            return new FileRowInfo(rowNumber, key.Trim(), extension, FileRowStatus.Included);
        }

        private static string BuildDuplicateKey(string fileName, string extension, UtilityConfig config)
        {
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);

            if (config.AllowedExtensions.Count > 0)
            {
                return $"{fileNameWithoutExtension}{extension}";
            }

            return config.DuplicateMatchMode switch
            {
                DuplicateMatchMode.FileNameOnly => fileNameWithoutExtension,
                DuplicateMatchMode.FileNameAndExtension => $"{fileNameWithoutExtension}{extension}",
                _ => fileName
            };
        }

        private static string ExtractFileName(string value)
        {
            var normalizedValue = value.Trim().Trim('"', '\'').Replace('\\', '/');
            var lastSeparatorIndex = normalizedValue.LastIndexOf('/');
            return lastSeparatorIndex >= 0
                ? normalizedValue[(lastSeparatorIndex + 1)..]
                : normalizedValue;
        }
    }

    private enum DuplicateMatchMode
    {
        FullFileName,
        FileNameOnly,
        FileNameAndExtension
    }

    private enum OutputMode
    {
        SameInputFile,
        SeparateOutputFile
    }

    private static string NormalizeExtension(string extension)
    {
        var trimmedExtension = extension.Trim();
        if (string.IsNullOrWhiteSpace(trimmedExtension))
        {
            return string.Empty;
        }

        return trimmedExtension.StartsWith(".", StringComparison.Ordinal)
            ? trimmedExtension.ToLowerInvariant()
            : $".{trimmedExtension.ToLowerInvariant()}";
    }

    private sealed class RunLogger : IDisposable
    {
        private readonly StreamWriter writer;

        private RunLogger(string logFilePath)
        {
            LogFilePath = logFilePath;
            writer = new StreamWriter(logFilePath, append: false) { AutoFlush = true };
        }

        public string LogFilePath { get; }

        public static RunLogger Create(string inputFilePathOrDirectory, string logFilePrefix)
        {
            var logDirectory = Directory.Exists(inputFilePathOrDirectory)
                ? inputFilePathOrDirectory
                : Path.GetDirectoryName(inputFilePathOrDirectory);

            if (string.IsNullOrWhiteSpace(logDirectory) || !Directory.Exists(logDirectory))
            {
                logDirectory = AppContext.BaseDirectory;
            }

            var safePrefix = string.Join("_", logFilePrefix.Split(Path.GetInvalidFileNameChars(), StringSplitOptions.RemoveEmptyEntries));
            if (string.IsNullOrWhiteSpace(safePrefix))
            {
                safePrefix = "RemoveDuplicates_Log";
            }

            var logFilePath = Path.Combine(logDirectory, $"{safePrefix}_{DateTime.Now:yyyyMMdd_HHmmss}.txt");
            return new RunLogger(logFilePath);
        }

        public void Info(string message)
        {
            Write("INFO", message, writeToConsole: true);
        }

        public void Error(string message, bool writeToConsole = true)
        {
            Write("ERROR", message, writeToConsole);
        }

        public void Dispose()
        {
            writer.Dispose();
        }

        private void Write(string level, string message, bool writeToConsole)
        {
            var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [{level}] {message}";
            writer.WriteLine(line);

            if (!writeToConsole)
            {
                return;
            }

            if (level == "ERROR")
            {
                Console.Error.WriteLine(line);
            }
            else
            {
                Console.WriteLine(line);
            }
        }
    }
}
