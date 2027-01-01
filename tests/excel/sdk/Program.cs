// `sdk LIST`: LIST has the path of a workbook on each line. One line of JSON for each: why the SDK refuses it, and its errors.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System.Text.Json;
var files = File.ReadAllLines(args[0]).Where(l => l.Length > 0).ToArray();
var lines = new string[files.Length];
Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = 2 }, i =>
{
    string? refused = null; var errors = new List<string>();
    try
    {
        using var stream = new MemoryStream(File.ReadAllBytes(files[i]), writable: false);
        using var book = SpreadsheetDocument.Open(stream, false);
        foreach (var e in new OpenXmlValidator(FileFormatVersions.Microsoft365) { MaxNumberOfErrors = 100 }.Validate(book)) errors.Add($"{e.Part?.Uri} {e.Path?.XPath}: {e.Id}: {e.Description}");
    }
    catch (Exception e) { refused = e.GetType().Name + ": " + e.Message; }
    lines[i] = JsonSerializer.Serialize(new { file = files[i], refused, errors });
});
foreach (var l in lines) Console.WriteLine(l);
