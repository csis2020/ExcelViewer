using ExcelDataReader;
using ExcelNumberFormat;
using System.Globalization;

namespace ExcelViewer;

internal sealed record Worksheet(string Name, int ColumnCount, List<object?[]> Rows)
{
    public Dictionary<(int Row, int Column), CellDecoration> Decorations { get; } = new();
    public List<MergedRange> MergedRanges { get; } = new();
    public List<double> ColumnWidths { get; } = new();
    public List<double> RowHeights { get; } = new();
    public Dictionary<(int Row, int Column), string> FormattedDates { get; } = new();
    public bool HasUnsupportedDateFormats { get; set; }

    public object? DisplayValue(int row, int column)
    {
        if (FormattedDates.TryGetValue((row, column), out var formatted))
            return formatted;
        var values = Rows[row];
        return column < values.Length ? values[column] : null;
    }
}

internal sealed record WorkbookFont(string Name, float SizeInPoints);
internal sealed record Workbook(List<Worksheet> Sheets, bool SupportsFormatting, WorkbookFont DefaultFont);

internal static class WorkbookReader
{
    public static Workbook Read(string path)
    {
        var sheets = new List<Worksheet>();
        using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var reader = ExcelReaderFactory.CreateReader(stream))
        {
            var culture = CultureInfo.CurrentCulture;
            var formats = new Dictionary<string, NumberFormat>();
            do
            {
                var rows = new List<object?[]>();
                var columnCount = 0;
                var sheet = new Worksheet(reader.Name, 0, rows);
                while (reader.Read())
                {
                    var rowIndex = rows.Count;
                    sheet.RowHeights.Add(reader.RowHeight);
                    var values = new object?[reader.FieldCount];
                    var lastValue = -1;
                    for (var i = 0; i < values.Length; i++)
                    {
                        values[i] = reader.GetValue(i);
                        if (values[i] is not null)
                            lastValue = i;
                        if (values[i] is DateTime or TimeSpan)
                        {
                            var formatString = reader.GetNumberFormatString(i, culture);
                            if (formatString is not null)
                            {
                                if (!formats.TryGetValue(formatString, out var format))
                                {
                                    format = new NumberFormat(formatString);
                                    formats.Add(formatString, format);
                                }
                                if (format.IsValid)
                                    sheet.FormattedDates[(rowIndex, i)] = format.Format(
                                        values[i] is TimeSpan duration ? RoundDuration(duration) : values[i]!, culture);
                                else
                                    sheet.HasUnsupportedDateFormats = true;
                            }
                        }
                    }

                    Array.Resize(ref values, lastValue + 1);
                    columnCount = Math.Max(columnCount, values.Length);
                    rows.Add(values);
                }
                for (var i = 0; i < reader.FieldCount; i++)
                    sheet.ColumnWidths.Add(reader.GetColumnWidth(i));
                sheets.Add(sheet with { ColumnCount = columnCount });
            } while (reader.NextResult());
        }

        var supportsFormatting = !string.Equals(Path.GetExtension(path), ".xlsb", StringComparison.OrdinalIgnoreCase);
        var font = supportsFormatting
            ? WorkbookFormatting.Read(path, sheets)
            : new WorkbookFont("Calibri", 11);
        return new Workbook(sheets, supportsFormatting, font);
    }

    private static TimeSpan RoundDuration(TimeSpan value)
    {
        var remainder = value.Ticks % TimeSpan.TicksPerMillisecond;
        var rounded = value.Ticks - remainder;
        if (Math.Abs(remainder) >= TimeSpan.TicksPerMillisecond / 2)
        {
            var adjustment = Math.Sign(remainder) * TimeSpan.TicksPerMillisecond;
            if (adjustment > 0 && rounded > TimeSpan.MaxValue.Ticks - adjustment ||
                adjustment < 0 && rounded < TimeSpan.MinValue.Ticks - adjustment)
                return value;
            rounded += adjustment;
        }
        return TimeSpan.FromTicks(rounded);
    }
}
