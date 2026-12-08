using System;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

class Program
{
    static int Main(string[] args)
    {
        int problems = 0;
        foreach (var path in args)
        {
            using var doc = SpreadsheetDocument.Open(path, false);
            var validator = new OpenXmlValidator(FileFormatVersions.Office2013);
            var errors = validator.Validate(doc).ToList();
            int charts = doc.WorkbookPart.WorksheetParts.Sum(w => w.DrawingsPart == null ? 0 : w.DrawingsPart.ChartParts.Count());
            Console.WriteLine($"{System.IO.Path.GetFileName(path)}: {doc.WorkbookPart.WorksheetParts.Count()} sheets, {charts} charts, {errors.Count} schema problems");
            foreach (var e in errors.Take(25))
                Console.WriteLine($"  {e.Part?.Uri} {e.Path?.XPath}: {e.Description}");
            problems += errors.Count;
        }
        return problems == 0 ? 0 : 1;
    }
}
