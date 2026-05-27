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
            logger.Info($"Log file   : {logger.LogFilePath}");

            var duplicateCount = ProcessWorkbook(config, logger);

            logger.Info($"Completed. Duplicate rows written: {duplicateCount}");
            logger.Info($"Output updated in same file: {config.InputFilePath}");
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

        if (config.BackupBeforeUpdate)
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
        var lastRowNumber = usedRange.LastRow().RowNumber();
        var lastColumnNumber = usedRange.LastColumn().ColumnNumber();
        logger.Info($"Input sheet: {inputSheet.Name}");
        logger.Info($"Header row : {config.HeaderRowNumber}");
        logger.Info($"File column: {config.FileNameColumnName} (column {fileNameColumnNumber})");
        logger.Info($"Rows found : {Math.Max(0, lastRowNumber - config.HeaderRowNumber)}");

        var dataRows = new List<DataRowInfo>();
        for (var rowNumber = config.HeaderRowNumber + 1; rowNumber <= lastRowNumber; rowNumber++)
        {
            var fileNameValue = inputSheet.Cell(rowNumber, fileNameColumnNumber).GetFormattedString();
            var duplicateKey = DuplicateKey.Create(fileNameValue, config);

            if (duplicateKey is not null)
            {
                dataRows.Add(new DataRowInfo(rowNumber, duplicateKey));
            }
        }

        var duplicateKeys = dataRows
            .GroupBy(row => row.DuplicateKey, StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Count() >= 2)
            .Select(group => group.Key)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var duplicateRows = dataRows
            .Where(row => duplicateKeys.Contains(row.DuplicateKey))
            .Select(row => row.RowNumber)
            .ToList();
        logger.Info($"Valid file name rows checked: {dataRows.Count}");
        logger.Info($"Duplicate file names found : {duplicateKeys.Count}");

        ReplaceDuplicatesWorksheet(workbook, config.DuplicateSheetName);
        var duplicateSheet = workbook.Worksheets.Add(config.DuplicateSheetName);

        CopyRow(inputSheet, duplicateSheet, config.HeaderRowNumber, 1, lastColumnNumber);

        var outputRowNumber = 2;
        foreach (var sourceRowNumber in duplicateRows)
        {
            CopyRow(inputSheet, duplicateSheet, sourceRowNumber, outputRowNumber, lastColumnNumber);
            outputRowNumber++;
        }

        duplicateSheet.Columns(1, lastColumnNumber).AdjustToContents();
        workbook.SaveAs(config.InputFilePath);
        logger.Info($"Duplicate sheet created: {config.DuplicateSheetName}");

        return duplicateRows.Count;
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

    private sealed record DataRowInfo(int RowNumber, string DuplicateKey);

    private sealed class UtilityConfig
    {
        public required string InputFilePath { get; init; }

        public string? InputSheetName { get; init; }

        public int HeaderRowNumber { get; init; } = 1;

        public string FileNameColumnName { get; init; } = "File name";

        public string DuplicateSheetName { get; init; } = "Duplicates";

        public bool CompareWithoutExtension { get; init; }

        public bool BackupBeforeUpdate { get; init; } = true;

        public bool PauseOnExit { get; init; } = true;

        public string LogFilePrefix { get; init; } = "RemoveDuplicates_Log";

        public IReadOnlySet<string> AllowedExtensions { get; init; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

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

            return new UtilityConfig
            {
                InputFilePath = resolvedInputFilePath,
                InputSheetName = ReadOptionalElement(root, "InputSheetName"),
                HeaderRowNumber = ReadOptionalInt(root, "HeaderRowNumber", defaultValue: 1),
                FileNameColumnName = ReadOptionalElement(root, "FileNameColumnName") ?? "File name",
                DuplicateSheetName = ReadOptionalElement(root, "DuplicateSheetName") ?? "Duplicates",
                CompareWithoutExtension = ReadOptionalBool(root, "CompareWithoutExtension", defaultValue: false),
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
        public static string? Create(string rawFileName, UtilityConfig config)
        {
            if (string.IsNullOrWhiteSpace(rawFileName))
            {
                return null;
            }

            var fileName = ExtractFileName(rawFileName.Trim());
            var extension = NormalizeExtension(Path.GetExtension(fileName));

            if (config.AllowedExtensions.Count > 0 && !config.AllowedExtensions.Contains(extension))
            {
                return null;
            }

            var key = config.CompareWithoutExtension
                ? Path.GetFileNameWithoutExtension(fileName)
                : fileName;

            return string.IsNullOrWhiteSpace(key) ? null : key.Trim();
        }

        private static string ExtractFileName(string value)
        {
            var normalizedValue = value.Replace('\\', '/');
            var lastSeparatorIndex = normalizedValue.LastIndexOf('/');
            return lastSeparatorIndex >= 0
                ? normalizedValue[(lastSeparatorIndex + 1)..]
                : normalizedValue;
        }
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
