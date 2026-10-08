using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

if (args.Length == 0)
{
    Console.Error.WriteLine("Usage: openxml-validator <workbook.xlsx> [...]");
    return 2;
}

var validator = new OpenXmlValidator();
var invalid = false;

foreach (var path in args)
{
    try
    {
        using var document = SpreadsheetDocument.Open(path, false);
        var errors = validator.Validate(document)
            .Take(100)
            .Select(error => new
            {
                error.Id,
                Type = error.ErrorType.ToString(),
                error.Description,
                Part = error.Part?.Uri.ToString(),
                Path = error.Path?.XPath,
            })
            .ToArray();

        var result = new
        {
            File = path,
            Valid = errors.Length == 0,
            Errors = errors,
        };
        Console.WriteLine(JsonSerializer.Serialize(result));
        invalid |= errors.Length > 0;
    }
    catch (Exception error)
    {
        invalid = true;
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            File = path,
            Valid = false,
            Errors = new[]
            {
                new
                {
                    Id = "package-open-failed",
                    Type = error.GetType().Name,
                    error.Message,
                    Part = (string?)null,
                    Path = (string?)null,
                },
            },
        }));
    }
}

return invalid ? 1 : 0;
