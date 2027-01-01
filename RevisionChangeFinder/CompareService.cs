using System;
using System.Collections.Generic;
using System.Linq;
using RevisionChangeFinder.Domain;

namespace RevisionChangeFinder.Application
{
    public interface ISheetReader
    {
        SheetData Read(string path);
    }

    public class CompareService
    {
        private readonly ISheetReader _reader;

        public CompareService(ISheetReader reader)
        {
            _reader = reader;
        }

        public List<string> GetHeaders(string path)
        {
            return _reader.Read(path).Headers;
        }

        // A null keyColumn means rows are matched by their position.
        public CompareResult Compare(string oldPath, string newPath, string keyColumn)
        {
            SheetData oldSheet = _reader.Read(oldPath);
            SheetData newSheet = _reader.Read(newPath);

            if (keyColumn != null &&
                (!oldSheet.Headers.Contains(keyColumn) || !newSheet.Headers.Contains(keyColumn)))
            {
                throw new InvalidOperationException("Key column '" + keyColumn + "' is not present in both files.");
            }

            var result = new CompareResult();

            foreach (string name in oldSheet.Headers.Union(newSheet.Headers))
            {
                ChangeType change = !oldSheet.Headers.Contains(name) ? ChangeType.Added
                    : !newSheet.Headers.Contains(name) ? ChangeType.Removed
                    : ChangeType.Unchanged;
                result.Columns.Add(new ColumnResult { Name = name, Change = change });
            }

            Dictionary<string, Dictionary<string, string>> oldRows = Index(oldSheet, keyColumn);
            Dictionary<string, Dictionary<string, string>> newRows = Index(newSheet, keyColumn);

            foreach (string key in newRows.Keys.Union(oldRows.Keys))
            {
                Dictionary<string, string> oldRow;
                Dictionary<string, string> newRow;
                bool inOld = oldRows.TryGetValue(key, out oldRow);
                bool inNew = newRows.TryGetValue(key, out newRow);

                var row = new RowResult
                {
                    Key = key,
                    Change = !inOld ? ChangeType.Added : !inNew ? ChangeType.Removed : ChangeType.Unchanged
                };

                foreach (ColumnResult column in result.Columns)
                {
                    var cell = new CellResult
                    {
                        OldValue = Value(oldRow, column.Name),
                        NewValue = Value(newRow, column.Name),
                        Change = row.Change
                    };

                    if (row.Change == ChangeType.Unchanged || row.Change == ChangeType.Modified)
                    {
                        if (column.Change != ChangeType.Unchanged)
                        {
                            cell.Change = column.Change;
                        }
                        else if (!string.Equals(cell.OldValue, cell.NewValue, StringComparison.Ordinal))
                        {
                            cell.Change = ChangeType.Modified;
                            row.Change = ChangeType.Modified;
                        }
                        else
                        {
                            cell.Change = ChangeType.Unchanged;
                        }
                    }

                    row.Cells.Add(cell);
                }

                result.Rows.Add(row);
            }

            return result;
        }

        private static Dictionary<string, Dictionary<string, string>> Index(SheetData sheet, string keyColumn)
        {
            var map = new Dictionary<string, Dictionary<string, string>>();
            var seen = new Dictionary<string, int>();

            for (int i = 0; i < sheet.Rows.Count; i++)
            {
                string key = keyColumn == null ? (i + 1).ToString() : sheet.Rows[i][keyColumn];
                int count;
                seen.TryGetValue(key, out count);
                seen[key] = ++count;

                // Duplicate keys are paired in the order in which they appear.
                map[count == 1 ? key : key + " (" + count + ")"] = sheet.Rows[i];
            }

            return map;
        }

        private static string Value(Dictionary<string, string> row, string column)
        {
            string value;
            return row != null && row.TryGetValue(column, out value) ? value : string.Empty;
        }
    }
}