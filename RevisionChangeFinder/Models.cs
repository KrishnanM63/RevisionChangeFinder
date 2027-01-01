using System.Collections.Generic;

namespace RevisionChangeFinder.Domain
{
    public enum ChangeType { Unchanged, Modified, Added, Removed }

    public class SheetData
    {
        public List<string> Headers { get; } = new List<string>();
        public List<Dictionary<string, string>> Rows { get; } = new List<Dictionary<string, string>>();
    }

    public class CellResult
    {
        public string OldValue { get; set; }
        public string NewValue { get; set; }
        public ChangeType Change { get; set; }
    }

    public class ColumnResult
    {
        public string Name { get; set; }
        public ChangeType Change { get; set; }
    }

    public class RowResult
    {
        public string Key { get; set; }
        public ChangeType Change { get; set; }
        public List<CellResult> Cells { get; } = new List<CellResult>();
    }

    public class CompareResult
    {
        public List<ColumnResult> Columns { get; } = new List<ColumnResult>();
        public List<RowResult> Rows { get; } = new List<RowResult>();
    }
}