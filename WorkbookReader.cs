using ExcelDataReader;

namespace ExcelViewer;

internal sealed record Worksheet(string Name, int ColumnCount, List<object?[]> Rows);

internal sealed record Workbook(List<Worksheet> Sheets);

internal static class WorkbookReader
{
    public static Workbook Read(string path)
    {
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var sheets = new List<Worksheet>();

        do
        {
            var rows = new List<object?[]>();
            var columnCount = 0;
            while (reader.Read())
            {
                var values = new object?[reader.FieldCount];
                var lastValue = -1;
                for (var i = 0; i < values.Length; i++)
                {
                    values[i] = reader.GetValue(i);
                    if (values[i] is not null)
                        lastValue = i;
                }

                Array.Resize(ref values, lastValue + 1);
                columnCount = Math.Max(columnCount, values.Length);
                rows.Add(values);
            }
            sheets.Add(new Worksheet(reader.Name, columnCount, rows));
        } while (reader.NextResult());

        return new Workbook(sheets);
    }
}
