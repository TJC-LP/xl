using System.Globalization;
using System.Text;
using System.Text.Json;
using ExcelDataReader;

Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
using var input = File.OpenRead(args[0]);
using var reader = ExcelReaderFactory.CreateReader(input, new ExcelReaderConfiguration {
    Password = Environment.GetEnvironmentVariable("XL_CORPUS_FIXTURE_PASSWORD")
});
using var json = new Utf8JsonWriter(Console.OpenStandardOutput());
json.WriteStartArray();
do {
    json.WriteStartObject();
    json.WriteString("name", reader.Name);
    json.WriteString("visibility", reader.VisibleState);
    json.WriteStartArray("cells");
    while (reader.Read()) {
        for (int col = 0; col < reader.FieldCount; col++) {
            object? value = reader.GetValue(col);
            var error = reader.GetCellError(col);
            if (value is null && error is null) continue;
            json.WriteStartArray();
            json.WriteNumberValue(reader.Depth);
            json.WriteNumberValue(col);
            // Use one numeric representation for all Excel number encodings.
            if (error.HasValue) {
                json.WriteStringValue("error");
                json.WriteStringValue(error.Value.ToString());
            } else {
                string kind = value switch {
                    DateTime => "datetime",
                    TimeSpan => "duration",
                    bool => "boolean",
                    string => "text",
                    _ => "number"
                };
                json.WriteStringValue(kind);
                switch (value) {
                    case DateTime date: json.WriteNumberValue(date.Ticks); break;
                    case TimeSpan time: json.WriteNumberValue(time.Ticks); break;
                    case bool flag: json.WriteBooleanValue(flag); break;
                    case string text: json.WriteStringValue(text); break;
                    default: json.WriteNumberValue(Convert.ToDouble(value, CultureInfo.InvariantCulture)); break;
                }
            }
            json.WriteEndArray();
        }
    }
    json.WriteEndArray();
    json.WriteEndObject();
} while (reader.NextResult());
json.WriteEndArray();
