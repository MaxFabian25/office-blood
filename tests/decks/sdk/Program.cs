// `sdk LIST`: LIST has a path on each line. One line of JSON for each file: slides, refusal, number of errors, and the errors.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System.Text.Json;
var files = File.ReadAllLines(args[0]).Where(l => l.Length > 0).ToArray();
var lines = new string[files.Length];
Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = 3 }, i =>
{
    var file = files[i]; string? refused = null; int slides = 0; var errors = new List<string>(); int count = 0;
    try
    {
        using var stream = new MemoryStream(File.ReadAllBytes(file), writable: false);
        using var deck = PresentationDocument.Open(stream, false);
        slides = deck.PresentationPart?.Presentation?.SlideIdList?.Count() ?? 0;
        foreach (var e in new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(deck)) { count++; if (errors.Count < 500) errors.Add($"{e.Part?.Uri}|{e.Id}|{e.Description}"); }
    }
    catch (Exception e) { refused = e.GetType().Name + ": " + e.Message; }
    lines[i] = JsonSerializer.Serialize(new { file, slides, refused, count, errors });
});
foreach (var l in lines) Console.WriteLine(l);
