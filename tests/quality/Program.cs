using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var results = new Dictionary<string, object>();
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
var paths = JsonSerializer.Deserialize<string[]>(File.ReadAllText(args[0]))!;
foreach (var path in paths)
{
    try
    {
        using OpenXmlPackage package = Path.GetExtension(path) switch
        {
            ".docx" => WordprocessingDocument.Open(path, false),
            ".xlsx" => SpreadsheetDocument.Open(path, false),
            ".pptx" => PresentationDocument.Open(path, false),
            _ => throw new ArgumentException("Unsupported file extension"),
        };
        results[path] = new
        {
            errors = validator.Validate(package)
                .Select(error => new { error.Id, error.Description, Part = error.Part?.Uri.ToString() })
                .ToArray(),
        };
    }
    catch (Exception error)
    {
        results[path] = new { error = error.Message };
    }
}
File.WriteAllText(args[1], JsonSerializer.Serialize(results));
