using System; using System.Linq; using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging; using DocumentFormat.OpenXml.Validation;
int bad = 0;
foreach (var f in args) {
  try {
    using var doc = PresentationDocument.Open(f, false);
    var errs = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(doc).ToList();
    Console.WriteLine($"{f}: {errs.Count} error(s)"); if (errs.Count > 0) bad++;
    foreach (var e in errs.Take(40))
      Console.WriteLine($"  {e.Part?.Uri} {e.Path?.XPath}: {e.Description}");
  } catch (Exception ex) { Console.WriteLine($"{f}: CANNOT OPEN {ex.Message}"); bad++; }
}
return bad;
