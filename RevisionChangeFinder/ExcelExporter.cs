using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using RevisionChangeFinder.Domain;

namespace RevisionChangeFinder.Infrastructure
{
    public class ExcelExporter
    {
        private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>
        /// Exports comparison results to a styled .xlsx workbook and returns the number of data rows written.
        /// </summary>
        public int Export(string filePath, CompareResult result, bool onlyChanges)
        {
            return Export(filePath, result, onlyChanges, null);
        }

        /// <summary>
        /// Exports comparison results (optionally filtered to a single column index) to a styled .xlsx workbook.
        /// </summary>
        public int Export(string filePath, CompareResult result, bool onlyChanges, int? focusColumnIndex)
        {
            if (result == null) throw new ArgumentNullException("result");

            var columnIndices = new List<int>();
            if (focusColumnIndex.HasValue && focusColumnIndex.Value >= 0 && focusColumnIndex.Value < result.Columns.Count)
            {
                columnIndices.Add(focusColumnIndex.Value);
            }
            else
            {
                for (int i = 0; i < result.Columns.Count; i++) columnIndices.Add(i);
            }

            var headers = new List<string>();
            headers.Add("Status");
            for (int i = 0; i < columnIndices.Count; i++)
            {
                ColumnResult col = result.Columns[columnIndices[i]];
                string suffix = col.Change == ChangeType.Unchanged ? string.Empty : " [" + col.Change + "]";
                headers.Add(col.Name + suffix);
            }

            var exportRows = new List<RowResult>();
            for (int i = 0; i < result.Rows.Count; i++)
            {
                RowResult row = result.Rows[i];
                if (onlyChanges && row.Change == ChangeType.Unchanged) continue;
                exportRows.Add(row);
            }

            double[] colWidths = CalculateColumnWidths(headers, exportRows, columnIndices);

            using (var stream = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Create))
            {
                WriteXmlEntry(archive, "[Content_Types].xml", BuildContentTypes());
                WriteXmlEntry(archive, "_rels/.rels", BuildRootRels());
                WriteXmlEntry(archive, "xl/workbook.xml", BuildWorkbook());
                WriteXmlEntry(archive, "xl/_rels/workbook.xml.rels", BuildWorkbookRels());
                WriteXmlEntry(archive, "xl/styles.xml", BuildStyles());
                WriteXmlEntry(archive, "xl/worksheets/sheet1.xml", BuildWorksheet(headers, exportRows, columnIndices, colWidths));
            }

            return exportRows.Count;
        }

        private static double[] CalculateColumnWidths(List<string> headers, List<RowResult> rows, List<int> columnIndices)
        {
            var widths = new double[headers.Count];
            for (int c = 0; c < headers.Count; c++)
            {
                widths[c] = (headers[c] ?? string.Empty).Length;
            }

            for (int r = 0; r < rows.Count; r++)
            {
                RowResult row = rows[r];
                int statusLen = row.Change.ToString().Length;
                if (statusLen > widths[0]) widths[0] = statusLen;

                for (int c = 0; c < columnIndices.Count; c++)
                {
                    int colIdx = columnIndices[c];
                    if (colIdx >= row.Cells.Count) continue;
                    string val = FormatCellValue(row.Cells[colIdx]);
                    if (val.Length > widths[c + 1]) widths[c + 1] = val.Length;
                }
            }

            for (int c = 0; c < widths.Length; c++)
            {
                double w = widths[c] + 4;
                if (w < 12) w = 12;
                if (w > 50) w = 50;
                widths[c] = w;
            }

            return widths;
        }

        private static string FormatCellValue(CellResult cell)
        {
            if (cell.Change == ChangeType.Modified)
                return (cell.OldValue ?? string.Empty) + " → " + (cell.NewValue ?? string.Empty);
            if (cell.Change == ChangeType.Removed)
                return cell.OldValue ?? string.Empty;
            return cell.NewValue ?? string.Empty;
        }

        private static int GetStyleIndex(ChangeType change)
        {
            switch (change)
            {
                case ChangeType.Modified: return 2;
                case ChangeType.Added: return 3;
                case ChangeType.Removed: return 4;
                default: return 5;
            }
        }

        private static XDocument BuildContentTypes()
        {
            XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(ct + "Types",
                    new XElement(ct + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                    new XElement(ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
                    new XElement(ct + "Override", new XAttribute("PartName", "/xl/workbook.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")),
                    new XElement(ct + "Override", new XAttribute("PartName", "/xl/worksheets/sheet1.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")),
                    new XElement(ct + "Override", new XAttribute("PartName", "/xl/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"))
                )
            );
        }

        private static XDocument BuildRootRels()
        {
            XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(rel + "Relationships",
                    new XElement(rel + "Relationship",
                        new XAttribute("Id", "rId1"),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                        new XAttribute("Target", "xl/workbook.xml"))
                )
            );
        }

        private static XDocument BuildWorkbook()
        {
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(MainNs + "workbook",
                    new XAttribute(XNamespace.Xmlns + "r", RelNs.NamespaceName),
                    new XElement(MainNs + "sheets",
                        new XElement(MainNs + "sheet",
                            new XAttribute("name", "Comparison"),
                            new XAttribute("sheetId", "1"),
                            new XAttribute(RelNs + "id", "rId1"))
                    )
                )
            );
        }

        private static XDocument BuildWorkbookRels()
        {
            XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(rel + "Relationships",
                    new XElement(rel + "Relationship",
                        new XAttribute("Id", "rId1"),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                        new XAttribute("Target", "worksheets/sheet1.xml")),
                    new XElement(rel + "Relationship",
                        new XAttribute("Id", "rId2"),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"),
                        new XAttribute("Target", "styles.xml"))
                )
            );
        }

        private static XDocument BuildStyles()
        {
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(MainNs + "styleSheet",
                    new XElement(MainNs + "fonts",
                        new XAttribute("count", "5"),
                        CreateFont("11", "FF1E293B", false), // 0: Default
                        CreateFont("11", "FFFFFFFF", true),  // 1: Header
                        CreateFont("11", "FF92400E", false), // 2: Modified
                        CreateFont("11", "FF166534", false), // 3: Added
                        CreateFont("11", "FF991B1B", false)  // 4: Removed
                    ),
                    new XElement(MainNs + "fills",
                        new XAttribute("count", "7"),
                        new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "none"))),
                        new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "gray125"))),
                        CreateSolidFill("FF1E293B"), // 2: Header
                        CreateSolidFill("FFFEF3C7"), // 3: Modified
                        CreateSolidFill("FFDCFCE7"), // 4: Added
                        CreateSolidFill("FFFEE2E2"), // 5: Removed
                        CreateSolidFill("FFFFFFFF")  // 6: White
                    ),
                    new XElement(MainNs + "borders",
                        new XAttribute("count", "2"),
                        new XElement(MainNs + "border",
                            new XElement(MainNs + "left"),
                            new XElement(MainNs + "right"),
                            new XElement(MainNs + "top"),
                            new XElement(MainNs + "bottom"),
                            new XElement(MainNs + "diagonal")),
                        new XElement(MainNs + "border",
                            CreateBorderSide("left", "FFE2E8F0"),
                            CreateBorderSide("right", "FFE2E8F0"),
                            CreateBorderSide("top", "FFE2E8F0"),
                            CreateBorderSide("bottom", "FFE2E8F0"),
                            new XElement(MainNs + "diagonal"))
                    ),
                    new XElement(MainNs + "cellStyleXfs",
                        new XAttribute("count", "1"),
                        new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0"))
                    ),
                    new XElement(MainNs + "cellXfs",
                        new XAttribute("count", "6"),
                        CreateCellXf(0, 0, 0), // 0: Default
                        CreateCellXf(1, 2, 1), // 1: Header
                        CreateCellXf(2, 3, 1), // 2: Modified
                        CreateCellXf(3, 4, 1), // 3: Added
                        CreateCellXf(4, 5, 1), // 4: Removed
                        CreateCellXf(0, 6, 1)  // 5: Unchanged
                    )
                )
            );
        }

        private static XElement CreateFont(string size, string colorRgb, bool bold)
        {
            var font = new XElement(MainNs + "font");
            if (bold) font.Add(new XElement(MainNs + "b"));
            font.Add(
                new XElement(MainNs + "sz", new XAttribute("val", size)),
                new XElement(MainNs + "color", new XAttribute("rgb", colorRgb)),
                new XElement(MainNs + "name", new XAttribute("val", "Calibri"))
            );
            return font;
        }

        private static XElement CreateSolidFill(string colorRgb)
        {
            return new XElement(MainNs + "fill",
                new XElement(MainNs + "patternFill",
                    new XAttribute("patternType", "solid"),
                    new XElement(MainNs + "fgColor", new XAttribute("rgb", colorRgb)),
                    new XElement(MainNs + "bgColor", new XAttribute("indexed", "64"))
                )
            );
        }

        private static XElement CreateBorderSide(string side, string colorRgb)
        {
            return new XElement(MainNs + side,
                new XAttribute("style", "thin"),
                new XElement(MainNs + "color", new XAttribute("rgb", colorRgb))
            );
        }

        private static XElement CreateCellXf(int fontId, int fillId, int borderId)
        {
            return new XElement(MainNs + "xf",
                new XAttribute("numFmtId", "0"),
                new XAttribute("fontId", fontId),
                new XAttribute("fillId", fillId),
                new XAttribute("borderId", borderId),
                new XAttribute("applyFont", "1"),
                new XAttribute("applyFill", "1"),
                new XAttribute("applyBorder", "1"),
                new XAttribute("applyAlignment", "1"),
                new XElement(MainNs + "alignment", new XAttribute("vertical", "center"))
            );
        }

        private static XDocument BuildWorksheet(List<string> headers, List<RowResult> rows, List<int> columnIndices, double[] colWidths)
        {
            var colsElement = new XElement(MainNs + "cols");
            for (int c = 0; c < colWidths.Length; c++)
            {
                colsElement.Add(new XElement(MainNs + "col",
                    new XAttribute("min", c + 1),
                    new XAttribute("max", c + 1),
                    new XAttribute("width", colWidths[c].ToString("0.##", System.Globalization.CultureInfo.InvariantCulture)),
                    new XAttribute("customWidth", "1")));
            }

            var sheetData = new XElement(MainNs + "sheetData");

            // Header row
            var headerRow = new XElement(MainNs + "row", new XAttribute("r", "1"), new XAttribute("ht", "24"), new XAttribute("customHeight", "1"));
            for (int c = 0; c < headers.Count; c++)
            {
                headerRow.Add(CreateInlineStringCell(GetColumnLetter(c) + "1", headers[c], 1));
            }
            sheetData.Add(headerRow);

            // Data rows
            for (int r = 0; r < rows.Count; r++)
            {
                int excelRowIndex = r + 2;
                RowResult row = rows[r];
                var rowEl = new XElement(MainNs + "row", new XAttribute("r", excelRowIndex));

                rowEl.Add(CreateInlineStringCell("A" + excelRowIndex, row.Change.ToString(), GetStyleIndex(row.Change)));

                for (int c = 0; c < columnIndices.Count; c++)
                {
                    int colIdx = columnIndices[c];
                    if (colIdx >= row.Cells.Count) continue;
                    CellResult cell = row.Cells[colIdx];
                    string colRef = GetColumnLetter(c + 1) + excelRowIndex;
                    rowEl.Add(CreateInlineStringCell(colRef, FormatCellValue(cell), GetStyleIndex(cell.Change)));
                }

                sheetData.Add(rowEl);
            }

            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(MainNs + "worksheet",
                    new XElement(MainNs + "sheetViews",
                        new XElement(MainNs + "sheetView",
                            new XAttribute("workbookViewId", "0"),
                            new XElement(MainNs + "pane",
                                new XAttribute("ySplit", "1"),
                                new XAttribute("topLeftCell", "A2"),
                                new XAttribute("activePane", "bottomLeft"),
                                new XAttribute("state", "frozen"))
                        )
                    ),
                    colsElement,
                    sheetData
                )
            );
        }

        private static XElement CreateInlineStringCell(string cellRef, string value, int styleIndex)
        {
            string safe = SanitizeXmlString(value);
            var textEl = new XElement(MainNs + "t", safe);
            if (safe.Length > 0 && (char.IsWhiteSpace(safe[0]) || char.IsWhiteSpace(safe[safe.Length - 1])))
            {
                textEl.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            }

            return new XElement(MainNs + "c",
                new XAttribute("r", cellRef),
                new XAttribute("t", "inlineStr"),
                new XAttribute("s", styleIndex),
                new XElement(MainNs + "is", textEl)
            );
        }

        private static string SanitizeXmlString(string input)
        {
            if (string.IsNullOrEmpty(input)) return string.Empty;
            var sb = new StringBuilder(input.Length);
            for (int i = 0; i < input.Length; i++)
            {
                char ch = input[i];
                if (ch == '\t' || ch == '\n' || ch == '\r' ||
                    (ch >= 0x20 && ch <= 0xD7FF) ||
                    (ch >= 0xE000 && ch <= 0xFFFD))
                {
                    sb.Append(ch);
                }
            }
            return sb.ToString();
        }

        private static string GetColumnLetter(int zeroBasedIndex)
        {
            int index = zeroBasedIndex + 1;
            var sb = new StringBuilder();
            while (index > 0)
            {
                int rem = (index - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                index = (index - 1) / 26;
            }
            return sb.ToString();
        }

        private static void WriteXmlEntry(ZipArchive archive, string entryPath, XDocument doc)
        {
            ZipArchiveEntry entry = archive.CreateEntry(entryPath, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            using (var writer = new StreamWriter(s, new UTF8Encoding(false)))
            {
                doc.Save(writer);
            }
        }
    }
}
