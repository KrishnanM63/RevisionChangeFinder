using System;
using System.Data;
using System.IO;
using System.Linq;
using RevisionChangeFinder.Application;
using RevisionChangeFinder.Domain;
using ExcelDataReader;

namespace RevisionChangeFinder.Infrastructure
{
    public class ExcelSheetReader : ISheetReader
    {
        // Reads the first worksheet and treats its first row as the header.
        public SheetData Read(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (IExcelDataReader reader = Path.GetExtension(path).Equals(".csv", StringComparison.OrdinalIgnoreCase)
                ? ExcelReaderFactory.CreateCsvReader(stream)
                : ExcelReaderFactory.CreateReader(stream))
            {
                DataSet set = reader.AsDataSet(new ExcelDataSetConfiguration
                {
                    ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true }
                });

                DataTable table = set.Tables[0];
                var sheet = new SheetData();

                foreach (DataColumn column in table.Columns)
                {
                    sheet.Headers.Add(column.ColumnName);
                }

                foreach (DataRow dataRow in table.Rows)
                {
                    var row = table.Columns.Cast<DataColumn>().ToDictionary(
                        c => c.ColumnName,
                        c => Convert.ToString(dataRow[c]).Trim());

                    if (row.Values.Any(v => v.Length > 0))
                    {
                        sheet.Rows.Add(row);
                    }
                }

                return sheet;
            }
        }
    }
}