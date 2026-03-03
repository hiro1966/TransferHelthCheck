using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;

namespace TransferHealthCheck
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("使い方: TransferHealthCheck.exe <仕様書.xlsx> <転送先.xlsx> <転送元1.xlsx> [転送元2.xlsx] ...");
                return 1;
            }

            string specPath = args[0];
            string destinationPath = args[1];
            var sourcePaths = new List<string>();
            for (int i = 2; i < args.Length; i++)
            {
                sourcePaths.Add(args[i]);
            }

            try
            {
                Run(specPath, destinationPath, sourcePaths);
                Console.WriteLine("転記処理が完了しました。");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("エラー: " + ex.Message);
                return 2;
            }
        }

        private static void Run(string specPath, string destinationPath, IEnumerable<string> sourcePaths)
        {
            if (!File.Exists(specPath))
            {
                throw new FileNotFoundException("仕様書が見つかりません。", specPath);
            }

            if (!File.Exists(destinationPath))
            {
                throw new FileNotFoundException("転送先ファイルが見つかりません。", destinationPath);
            }

            using (IWorkbook specWorkbook = OpenWorkbookReadOnly(specPath))
            {
                var rules = LoadRules(specWorkbook);
                if (rules.Count == 0)
                {
                    throw new InvalidOperationException("仕様書に有効な転記ルールが見つかりません。1行目をヘッダー行として、2行目以降にルールを記載してください。");
                }

                IWorkbook destinationWorkbook;
                using (var destinationStream = new FileStream(destinationPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    destinationWorkbook = CreateWorkbook(destinationPath, destinationStream);
                }

                foreach (string sourcePath in sourcePaths)
                {
                    if (!File.Exists(sourcePath))
                    {
                        Console.WriteLine($"警告: 転送元ファイルが存在しないためスキップします: {sourcePath}");
                        continue;
                    }

                    Console.WriteLine($"転送元処理開始: {sourcePath}");

                    using (IWorkbook sourceWorkbook = OpenWorkbookReadOnly(sourcePath))
                    {
                        ApplyRules(rules, sourceWorkbook, destinationWorkbook, Path.GetFileName(sourcePath));
                    }

                    Console.WriteLine($"転送元処理終了: {sourcePath}");
                }

                using (var output = new FileStream(destinationPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    destinationWorkbook.Write(output);
                }

                destinationWorkbook.Close();
            }
        }

        private static List<TransferRule> LoadRules(IWorkbook specWorkbook)
        {
            ISheet sheet = specWorkbook.GetSheetAt(0);
            IRow header = sheet.GetRow(sheet.FirstRowNum);
            if (header == null)
            {
                return new List<TransferRule>();
            }

            var headerMap = BuildHeaderMap(header);
            int? sourceSheetCol = FindColumn(headerMap, "転送元シート", "SourceSheet");
            int? sourceCellCol = FindColumn(headerMap, "転送元セル", "SourceCell");
            int? destinationSheetCol = FindColumn(headerMap, "転送先シート", "DestinationSheet");
            int? destinationCellCol = FindColumn(headerMap, "転送先セル", "DestinationCell");
            int? sourceFileCol = FindColumn(headerMap, "転送元ファイル", "SourceFile");

            if (sourceSheetCol == null || sourceCellCol == null || destinationSheetCol == null || destinationCellCol == null)
            {
                throw new InvalidOperationException("仕様書ヘッダーが不足しています。必要列: 転送元シート/転送元セル/転送先シート/転送先セル");
            }

            var rules = new List<TransferRule>();
            for (int r = sheet.FirstRowNum + 1; r <= sheet.LastRowNum; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null)
                {
                    continue;
                }

                string srcSheet = ReadString(row.GetCell(sourceSheetCol.Value));
                string srcCell = ReadString(row.GetCell(sourceCellCol.Value));
                string dstSheet = ReadString(row.GetCell(destinationSheetCol.Value));
                string dstCell = ReadString(row.GetCell(destinationCellCol.Value));
                string sourceFilePattern = sourceFileCol.HasValue ? ReadString(row.GetCell(sourceFileCol.Value)) : string.Empty;

                if (string.IsNullOrWhiteSpace(srcSheet) || string.IsNullOrWhiteSpace(srcCell) || string.IsNullOrWhiteSpace(dstSheet) || string.IsNullOrWhiteSpace(dstCell))
                {
                    continue;
                }

                rules.Add(new TransferRule(srcSheet.Trim(), srcCell.Trim(), dstSheet.Trim(), dstCell.Trim(), sourceFilePattern?.Trim()));
            }

            return rules;
        }

        private static void ApplyRules(List<TransferRule> rules, IWorkbook sourceWorkbook, IWorkbook destinationWorkbook, string sourceFileName)
        {
            foreach (var rule in rules)
            {
                if (!rule.IsMatchSourceFile(sourceFileName))
                {
                    continue;
                }

                ISheet sourceSheet = sourceWorkbook.GetSheet(rule.SourceSheetName);
                if (sourceSheet == null)
                {
                    Console.WriteLine($"警告: 転送元シートが見つかりません。sheet={rule.SourceSheetName}");
                    continue;
                }

                ISheet destinationSheet = destinationWorkbook.GetSheet(rule.DestinationSheetName)
                    ?? destinationWorkbook.CreateSheet(rule.DestinationSheetName);

                var sourceRef = new CellReference(rule.SourceCellAddress);
                var destinationRef = new CellReference(rule.DestinationCellAddress);

                IRow sourceRow = sourceSheet.GetRow(sourceRef.Row);
                ICell sourceCell = sourceRow?.GetCell(sourceRef.Col);

                IRow destinationRow = destinationSheet.GetRow(destinationRef.Row) ?? destinationSheet.CreateRow(destinationRef.Row);
                ICell destinationCell = destinationRow.GetCell(destinationRef.Col) ?? destinationRow.CreateCell(destinationRef.Col);

                CopyCellValue(sourceCell, destinationCell);
            }
        }

        private static void CopyCellValue(ICell source, ICell destination)
        {
            if (source == null)
            {
                destination.SetBlank();
                return;
            }

            switch (source.CellType)
            {
                case CellType.String:
                    destination.SetCellValue(source.StringCellValue);
                    break;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(source))
                    {
                        destination.SetCellValue(source.DateCellValue);
                    }
                    else
                    {
                        destination.SetCellValue(source.NumericCellValue);
                    }
                    break;
                case CellType.Boolean:
                    destination.SetCellValue(source.BooleanCellValue);
                    break;
                case CellType.Formula:
                    destination.SetCellFormula(source.CellFormula);
                    break;
                case CellType.Error:
                    destination.SetCellErrorValue(source.ErrorCellValue);
                    break;
                case CellType.Blank:
                case CellType.Unknown:
                default:
                    destination.SetBlank();
                    break;
            }
        }

        private static IWorkbook OpenWorkbookReadOnly(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                return CreateWorkbook(path, stream);
            }
        }

        private static IWorkbook CreateWorkbook(string path, Stream input)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".xls")
            {
                return new HSSFWorkbook(input);
            }

            if (ext == ".xlsx" || ext == ".xlsm")
            {
                return new XSSFWorkbook(input);
            }

            throw new NotSupportedException("未対応の拡張子です: " + ext);
        }

        private static Dictionary<string, int> BuildHeaderMap(IRow header)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = header.FirstCellNum; c < header.LastCellNum; c++)
            {
                ICell cell = header.GetCell(c);
                string value = ReadString(cell);
                if (!string.IsNullOrWhiteSpace(value) && !map.ContainsKey(value.Trim()))
                {
                    map[value.Trim()] = c;
                }
            }

            return map;
        }

        private static int? FindColumn(Dictionary<string, int> headerMap, params string[] aliases)
        {
            foreach (var name in aliases)
            {
                if (headerMap.TryGetValue(name, out int index))
                {
                    return index;
                }
            }

            return null;
        }

        private static string ReadString(ICell cell)
        {
            if (cell == null)
            {
                return string.Empty;
            }

            switch (cell.CellType)
            {
                case CellType.String:
                    return cell.StringCellValue;
                case CellType.Numeric:
                    return cell.NumericCellValue.ToString(CultureInfo.InvariantCulture);
                case CellType.Boolean:
                    return cell.BooleanCellValue ? "TRUE" : "FALSE";
                case CellType.Formula:
                    return cell.ToString();
                case CellType.Blank:
                case CellType.Error:
                case CellType.Unknown:
                default:
                    return string.Empty;
            }
        }
    }

    internal sealed class TransferRule
    {
        public TransferRule(string sourceSheetName, string sourceCellAddress, string destinationSheetName, string destinationCellAddress, string sourceFilePattern)
        {
            SourceSheetName = sourceSheetName;
            SourceCellAddress = sourceCellAddress;
            DestinationSheetName = destinationSheetName;
            DestinationCellAddress = destinationCellAddress;
            SourceFilePattern = sourceFilePattern ?? string.Empty;
        }

        public string SourceSheetName { get; }
        public string SourceCellAddress { get; }
        public string DestinationSheetName { get; }
        public string DestinationCellAddress { get; }
        public string SourceFilePattern { get; }

        public bool IsMatchSourceFile(string sourceFileName)
        {
            if (string.IsNullOrWhiteSpace(SourceFilePattern))
            {
                return true;
            }

            return sourceFileName.Equals(SourceFilePattern, StringComparison.OrdinalIgnoreCase);
        }
    }
}
