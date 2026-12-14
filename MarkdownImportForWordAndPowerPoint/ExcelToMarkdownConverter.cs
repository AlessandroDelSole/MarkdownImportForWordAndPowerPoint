using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace MarkdownImportForWordAndPowerPoint
{
    /// <summary>
    /// Converts a .xlsx workbook to Markdown using the Open XML SDK.
    /// Supported:
    ///  - every visible worksheet, in workbook order, as a Markdown table
    ///  - a "# Sheet name" heading per sheet when more than one sheet has content
    ///  - the first non-empty row as the table header row
    ///  - shared and inline strings, numbers, booleans, errors and cached formula values
    ///  - dates, times and percentages according to the cell number format
    ///  - merged cells (value in the top-left cell, covered cells left empty)
    ///  - hyperlinks as [text](url)
    /// Ignored: hidden sheets, charts, pictures, pivot tables, comments, conditional formatting.
    /// Markdown special characters found in the text are escaped.
    /// </summary>
    internal static class ExcelToMarkdownConverter
    {
        // An underscore at the start or end of a word could be read as emphasis; intra-word underscores are safe.
        private static readonly Regex UnderscoreAtWordEdge =
            new Regex(@"(?<![\p{L}\p{N}])_|_(?![\p{L}\p{N}])", RegexOptions.Compiled);

        // Built-in Excel number format ids that represent dates and/or times.
        private static readonly HashSet<uint> DateFormatIds = new HashSet<uint>
        {
            14, 15, 16, 17, 18, 19, 20, 21, 22,
            27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
            45, 46, 47, 50, 57
        };

        // Built-in Excel number format ids that represent times without a date.
        private static readonly HashSet<uint> TimeFormatIds = new HashSet<uint> { 18, 19, 20, 21, 45, 46, 47 };

        public static string ConvertFile(string xlsxPath)
        {
            using (var document = SpreadsheetDocument.Open(xlsxPath, false))
            {
                WorkbookPart workbookPart = document.WorkbookPart;
                if (workbookPart?.Workbook?.Sheets == null)
                {
                    return string.Empty;
                }

                var sharedStrings = ReadSharedStrings(workbookPart);
                var numberFormats = ReadNumberFormats(workbookPart);

                var sheets = new List<KeyValuePair<string, string>>();
                foreach (Sheet sheet in workbookPart.Workbook.Sheets.Elements<Sheet>())
                {
                    if (sheet.State != null &&
                        (sheet.State.Value == SheetStateValues.Hidden ||
                         sheet.State.Value == SheetStateValues.VeryHidden))
                    {
                        continue;
                    }

                    if (sheet.Id?.Value == null ||
                        !(workbookPart.GetPartById(sheet.Id.Value) is WorksheetPart worksheetPart))
                    {
                        continue;
                    }

                    string table = RenderSheet(worksheetPart, sharedStrings, numberFormats);
                    if (table.Length > 0)
                    {
                        sheets.Add(new KeyValuePair<string, string>(sheet.Name?.Value ?? string.Empty, table));
                    }
                }

                if (sheets.Count == 0)
                {
                    return string.Empty;
                }

                if (sheets.Count == 1)
                {
                    return sheets[0].Value + "\n";
                }

                var sb = new StringBuilder();
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (i > 0)
                    {
                        sb.Append("\n\n");
                    }

                    sb.Append("# ").Append(EscapeInline(sheets[i].Key)).Append("\n\n").Append(sheets[i].Value);
                }

                return sb.Append("\n").ToString();
            }
        }

        private static List<string> ReadSharedStrings(WorkbookPart workbookPart)
        {
            var result = new List<string>();
            SharedStringTable table = workbookPart.SharedStringTablePart?.SharedStringTable;
            if (table == null)
            {
                return result;
            }

            foreach (SharedStringItem item in table.Elements<SharedStringItem>())
            {
                result.Add(item.InnerText ?? string.Empty);
            }

            return result;
        }

        /// <summary>
        /// Maps a cell style index to its number format code (custom formats only;
        /// built-in formats are recognized by id in <see cref="FormatNumber"/>).
        /// </summary>
        private static Dictionary<uint, string> ReadNumberFormats(WorkbookPart workbookPart)
        {
            var result = new Dictionary<uint, string>();
            Stylesheet stylesheet = workbookPart.WorkbookStylesPart?.Stylesheet;
            if (stylesheet?.CellFormats == null)
            {
                return result;
            }

            var customFormats = new Dictionary<uint, string>();
            if (stylesheet.NumberingFormats != null)
            {
                foreach (NumberingFormat format in stylesheet.NumberingFormats.Elements<NumberingFormat>())
                {
                    if (format.NumberFormatId?.Value != null && format.FormatCode?.Value != null)
                    {
                        customFormats[format.NumberFormatId.Value] = format.FormatCode.Value;
                    }
                }
            }

            uint styleIndex = 0;
            foreach (CellFormat cellFormat in stylesheet.CellFormats.Elements<CellFormat>())
            {
                uint formatId = cellFormat.NumberFormatId?.Value ?? 0;
                if (customFormats.TryGetValue(formatId, out string code))
                {
                    result[styleIndex] = code;
                }
                else if (formatId != 0)
                {
                    // Keep the built-in id so date, time and percent formats can be recognized.
                    result[styleIndex] = "#" + formatId.ToString(CultureInfo.InvariantCulture);
                }

                styleIndex++;
            }

            return result;
        }

        private static string RenderSheet(
            WorksheetPart worksheetPart,
            List<string> sharedStrings,
            Dictionary<uint, string> numberFormats)
        {
            Worksheet worksheet = worksheetPart.Worksheet;
            SheetData sheetData = worksheet?.GetFirstChild<SheetData>();
            if (sheetData == null)
            {
                return string.Empty;
            }

            var hyperlinks = ReadHyperlinks(worksheetPart, worksheet);

            // Row index -> (column index -> rendered cell text). Indexes are zero-based.
            var rows = new SortedDictionary<int, Dictionary<int, string>>();
            int minColumn = int.MaxValue;
            int maxColumn = -1;

            foreach (Row row in sheetData.Elements<Row>())
            {
                int rowIndex = row.RowIndex?.Value != null ? (int)row.RowIndex.Value - 1 : rows.Count;
                foreach (Cell cell in row.Elements<Cell>())
                {
                    string text = RenderCell(cell, sharedStrings, numberFormats, hyperlinks);
                    if (text.Length == 0)
                    {
                        continue;
                    }

                    int columnIndex = ColumnIndex(cell.CellReference?.Value);
                    if (columnIndex < 0)
                    {
                        continue;
                    }

                    if (!rows.TryGetValue(rowIndex, out Dictionary<int, string> cells))
                    {
                        cells = new Dictionary<int, string>();
                        rows[rowIndex] = cells;
                    }

                    cells[columnIndex] = text;
                    minColumn = Math.Min(minColumn, columnIndex);
                    maxColumn = Math.Max(maxColumn, columnIndex);
                }
            }

            if (rows.Count == 0 || maxColumn < 0)
            {
                return string.Empty;
            }

            int columns = maxColumn - minColumn + 1;
            var sb = new StringBuilder();
            bool isHeader = true;
            foreach (KeyValuePair<int, Dictionary<int, string>> row in rows)
            {
                var cells = new List<string>(columns);
                for (int column = minColumn; column <= maxColumn; column++)
                {
                    row.Value.TryGetValue(column, out string text);
                    if (isHeader && string.IsNullOrEmpty(text))
                    {
                        text = "Column" + (column - minColumn + 1).ToString(CultureInfo.InvariantCulture);
                    }

                    cells.Add(text ?? string.Empty);
                }

                if (!isHeader)
                {
                    sb.Append("\n");
                }

                sb.Append("| ").Append(string.Join(" | ", cells)).Append(" |");

                if (isHeader)
                {
                    sb.Append("\n|").Append(string.Concat(Enumerable.Repeat(" --- |", columns)));
                    isHeader = false;
                }
            }

            return sb.ToString();
        }

        private static Dictionary<string, string> ReadHyperlinks(WorksheetPart worksheetPart, Worksheet worksheet)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Hyperlinks hyperlinks = worksheet?.GetFirstChild<Hyperlinks>();
            if (hyperlinks == null)
            {
                return result;
            }

            foreach (Hyperlink hyperlink in hyperlinks.Elements<Hyperlink>())
            {
                string reference = hyperlink.Reference?.Value;
                string id = hyperlink.Id?.Value;
                if (string.IsNullOrEmpty(reference) || string.IsNullOrEmpty(id))
                {
                    continue;
                }

                HyperlinkRelationship relationship = worksheetPart.HyperlinkRelationships
                    .FirstOrDefault(r => r.Id == id);
                if (relationship?.Uri != null)
                {
                    result[reference] = relationship.Uri.ToString();
                }
            }

            return result;
        }

        private static string RenderCell(
            Cell cell,
            List<string> sharedStrings,
            Dictionary<uint, string> numberFormats,
            Dictionary<string, string> hyperlinks)
        {
            string text = CellText(cell, sharedStrings, numberFormats);
            if (text.Length == 0)
            {
                return string.Empty;
            }

            text = text.Replace("\r\n", " ").Replace("\n", " ").Replace("\r", " ").Trim();
            if (text.Length == 0)
            {
                return string.Empty;
            }

            string reference = cell.CellReference?.Value;
            if (reference != null && hyperlinks.TryGetValue(reference, out string url))
            {
                string safeUrl = url.Replace(" ", "%20").Replace("(", "%28").Replace(")", "%29");
                return "[" + EscapeInline(text) + "](" + safeUrl + ")";
            }

            return EscapeInline(text);
        }

        private static string CellText(
            Cell cell,
            List<string> sharedStrings,
            Dictionary<uint, string> numberFormats)
        {
            CellValues? dataType = cell.DataType?.Value;
            string rawValue = cell.CellValue?.Text;

            if (dataType == CellValues.InlineString)
            {
                return cell.InlineString?.InnerText ?? string.Empty;
            }

            if (rawValue == null)
            {
                return string.Empty;
            }

            if (dataType == CellValues.SharedString)
            {
                return int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) &&
                       index >= 0 && index < sharedStrings.Count
                    ? sharedStrings[index]
                    : string.Empty;
            }

            if (dataType == CellValues.Boolean)
            {
                return rawValue == "1" || string.Equals(rawValue, "true", StringComparison.OrdinalIgnoreCase)
                    ? "TRUE"
                    : "FALSE";
            }

            if (dataType == CellValues.Error || dataType == CellValues.String)
            {
                // Error text as shown by Excel; String is the cached result of a formula.
                return rawValue;
            }

            if (dataType == CellValues.Date)
            {
                return DateTime.TryParse(rawValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)
                    ? FormatDate(date, timeOnly: false)
                    : rawValue;
            }

            // Numeric cell, possibly the cached value of a formula.
            if (!double.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            {
                return rawValue;
            }

            string formatCode = null;
            if (cell.StyleIndex?.Value != null)
            {
                numberFormats.TryGetValue(cell.StyleIndex.Value, out formatCode);
            }

            return FormatNumber(number, formatCode);
        }

        private static string FormatNumber(double number, string formatCode)
        {
            if (formatCode != null && formatCode.StartsWith("#", StringComparison.Ordinal) &&
                uint.TryParse(formatCode.Substring(1), out uint formatId))
            {
                if (DateFormatIds.Contains(formatId))
                {
                    return FormatDate(DateTime.FromOADate(number), TimeFormatIds.Contains(formatId));
                }

                if (formatId == 9)
                {
                    return (number * 100).ToString("0", CultureInfo.CurrentCulture) + "%";
                }

                if (formatId == 10)
                {
                    return (number * 100).ToString("0.00", CultureInfo.CurrentCulture) + "%";
                }
            }
            else if (!string.IsNullOrEmpty(formatCode))
            {
                string firstSection = formatCode.Split(';')[0];
                if (IsDateFormat(firstSection))
                {
                    bool timeOnly = !firstSection.Contains("y") && !firstSection.Contains("d");
                    return FormatDate(DateTime.FromOADate(number), timeOnly);
                }

                if (firstSection.Contains("%"))
                {
                    int decimals = DecimalPlaces(firstSection);
                    string pattern = decimals > 0 ? "0." + new string('0', decimals) : "0";
                    return (number * 100).ToString(pattern, CultureInfo.CurrentCulture) + "%";
                }
            }

            return number.ToString("0.################", CultureInfo.CurrentCulture);
        }

        private static bool IsDateFormat(string formatCode)
        {
            // Quoted literals and bracketed sections (colors, conditions) are not format tokens.
            string cleaned = Regex.Replace(formatCode, "\"[^\"]*\"|\\[[^\\]]*\\]", string.Empty).ToLowerInvariant();
            return cleaned.Contains("yy") || cleaned.Contains("dd") ||
                   (cleaned.Contains("h") && cleaned.Contains(":")) ||
                   (cleaned.Contains("m") && (cleaned.Contains("/") || cleaned.Contains("-")));
        }

        private static int DecimalPlaces(string formatCode)
        {
            int dot = formatCode.IndexOf('.');
            if (dot < 0)
            {
                return 0;
            }

            int count = 0;
            for (int i = dot + 1; i < formatCode.Length && (formatCode[i] == '0' || formatCode[i] == '#'); i++)
            {
                count++;
            }

            return count;
        }

        private static string FormatDate(DateTime date, bool timeOnly)
        {
            if (timeOnly)
            {
                return date.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            }

            return date.TimeOfDay == TimeSpan.Zero
                ? date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                : date.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Zero-based column index from a cell reference such as "BC12", or -1 when unknown.
        /// </summary>
        private static int ColumnIndex(string cellReference)
        {
            if (string.IsNullOrEmpty(cellReference))
            {
                return -1;
            }

            int column = 0;
            bool any = false;
            foreach (char c in cellReference)
            {
                if (c >= 'A' && c <= 'Z')
                {
                    column = column * 26 + (c - 'A' + 1);
                    any = true;
                }
                else if (c >= 'a' && c <= 'z')
                {
                    column = column * 26 + (c - 'a' + 1);
                    any = true;
                }
                else
                {
                    break;
                }
            }

            return any ? column - 1 : -1;
        }

        /// <summary>
        /// Escapes characters that Markdown would interpret inside a table cell.
        /// </summary>
        private static string EscapeInline(string text)
        {
            var sb = new StringBuilder(text.Length + 8);

            foreach (char c in text)
            {
                if (c == '\\' || c == '*' || c == '`' || c == '[' || c == ']' || c == '<' || c == '|')
                {
                    sb.Append('\\');
                }

                sb.Append(c);
            }

            return UnderscoreAtWordEdge.Replace(sb.ToString(), "\\_");
        }
    }
}
