// PDF Text Extraction Test - using PdfPig
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using System.Text;
using System.Text.RegularExpressions;

var pdfPath = @"C:\Users\Cameron\OneDrive - Buckingham Tool Corp\Desktop\CncJobShop\Kanban\10524778_Tools_temp\p25927wd2.pdf";
if (!File.Exists(pdfPath)) { Console.WriteLine($"ERROR: PDF not found at: {pdfPath}"); return; }

Console.WriteLine(new string('=', 80));
Console.WriteLine("PDF TEXT EXTRACTION TEST");
Console.WriteLine($"File: {Path.GetFileName(pdfPath)}");
Console.WriteLine($"Size: {new FileInfo(pdfPath).Length:N0} bytes");
Console.WriteLine(new string('=', 80));
try {
using var document = PdfDocument.Open(pdfPath);
Console.WriteLine($"\nNumber of pages: {document.NumberOfPages}");
Console.WriteLine("--- APPROACH 1: Full Page Text ---");
var allText = new StringBuilder();
for (int i = 1; i <= document.NumberOfPages; i++) {
  var page = document.GetPage(i);
  Console.WriteLine($"\nPAGE {i} (Width: {page.Width:F1}, Height: {page.Height:F1})");
  Console.WriteLine($"  Letters: {page.Letters.Count}");
  var words = page.GetWords();
  Console.WriteLine($"  Words: {words.Count()}");
  if (words.Any()) {
    Console.WriteLine("  ALL WORDS:");
    foreach (var word in words) {
      var fl = word.Letters.FirstOrDefault();
      var fs = fl != null ? fl.FontSize : 0;
      Console.WriteLine($"  [{word.BoundingBox.Left:F1},{word.BoundingBox.Bottom:F1}] \"{word.Text}\" (sz:{fs:F1})");
      allText.AppendLine(word.Text);
    }
  } else Console.WriteLine("  ** NO WORDS **");
  // Raw letters
  Console.WriteLine($"\n  RAW LETTERS ({page.Letters.Count}):");
  if (page.Letters.Count > 0) {
    foreach (var lg in page.Letters.GroupBy(l => Math.Round(l.Location.Y, 0)).OrderByDescending(g => g.Key)) {
      var lt = new StringBuilder(); double lx = -999;
      foreach (var le in lg.OrderBy(l => l.Location.X)) {
        if (lx > -999 && (le.Location.X - lx) > 3.0) lt.Append(' ');
        lt.Append(le.Value); lx = le.Location.X + le.Width; }
      Console.WriteLine($"  Y={lg.Key,7:F1}: {lt}"); } }
  else Console.WriteLine("  ** NO LETTERS **");
}
// APPROACH 2: Pattern Search
Console.WriteLine("\n" + new string('=', 80));
Console.WriteLine("--- APPROACH 2: Title Block Pattern Search ---");
Console.WriteLine(new string('=', 80));
var fullText = allText.ToString();
var patterns = new Dictionary<string, string> {
  ["Part Number"] = @"(?:PART\s*(?:NO|NUMBER|#)|P/?N|DWG\s*(?:NO|NUMBER))\s*[:\.]?\s*(\S+)",
  ["Material"] = @"(?:MATERIAL|MAT(?:'L|L)?|MATL)\s*[:\.]?\s*(.+)",
  ["Description"] = @"(?:DESC(?:RIPTION)?|NAME|TITLE)\s*[:\.]?\s*(.+)",
  ["Revision"] = @"(?:REV(?:ISION)?)\s*[:\.]?\s*(\S+)",
  ["Scale"] = @"(?:SCALE)\s*[:\.]?\s*(\S+)",
  ["Drawn By"] = @"(?:DRAWN\s*(?:BY)?|DWN)\s*[:\.]?\s*(\S+)",
  ["Date"] = @"(?:DATE)\s*[:\.]?\s*([\d/\-]+)",
  ["Dimension mm"] = @"(\d+\.?\d*)\s*(?:mm|MM)",
  ["GKN/Customer"] = @"(?:GKN|CUSTOMER|COMPANY)\s*[:\.]?\s*(.+)",
};
foreach (var kvp in patterns) {
  var label = kvp.Key; var pattern = kvp.Value;
  var matches = Regex.Matches(fullText, pattern, RegexOptions.IgnoreCase | RegexOptions.Multiline);
  if (matches.Count > 0) {
    Console.WriteLine($"\n  {label}:");
    foreach (Match m in matches)
      Console.WriteLine($"    \"{m.Value}\" -> \"{m.Groups[1].Value}\"");
  } else Console.WriteLine($"\n  {label}: ** NOT FOUND **");
}
// APPROACH 3: Spatial Analysis
Console.WriteLine("\n" + new string('=', 80));
Console.WriteLine("--- APPROACH 3: Spatial Analysis (Title Block Region) ---");
Console.WriteLine(new string('=', 80));
for (int i = 1; i <= document.NumberOfPages; i++) {
  var page = document.GetPage(i);
  var pw = page.Width; var ph = page.Height;
  var tbL = page.Letters.Where(l => l.Location.Y < ph * 0.30 && l.Location.X > pw * 0.50).ToList();
  Console.WriteLine($"\n  PAGE {i} - Bottom-Right ({tbL.Count} letters):");
  var search = tbL.Count > 0 ? tbL : page.Letters.Where(l => l.Location.Y < ph * 0.40).ToList();
  if (tbL.Count == 0) Console.WriteLine($"  (expanded to bottom 40%: {search.Count} letters)");
  if (search.Count > 0) {
    foreach (var lg in search.GroupBy(l => Math.Round(l.Location.Y, 0)).OrderByDescending(g => g.Key)) {
      var lt = new StringBuilder(); double lx = -999;
      foreach (var ltr in lg.OrderBy(l => l.Location.X))
        { if (lx > -999 && (ltr.Location.X - lx) > 3.0) lt.Append(' '); lt.Append(ltr.Value); lx = ltr.Location.X + ltr.Width; }
      Console.WriteLine($"    Y={lg.Key,7:F1}: {lt}"); } } }

// APPROACH 4: Font analysis
Console.WriteLine("\n" + new string('=', 80));
Console.WriteLine("--- APPROACH 4: Font & Size Analysis ---");
Console.WriteLine(new string('=', 80));
for (int i = 1; i <= document.NumberOfPages; i++) {
  var page = document.GetPage(i);
  Console.WriteLine($"\n  PAGE {i} fonts:");
  foreach (var fg in page.Letters.GroupBy(l => new { Font = l.FontName ?? "?", Size = Math.Round(l.FontSize, 1) }).OrderByDescending(g => g.Count())) {
    var sv = string.Join("", fg.Take(50).Select(l => string.IsNullOrEmpty(l.Value) ? " " : l.Value)).Trim();
    Console.WriteLine($"    {fg.Key.Font,-30} sz:{fg.Key.Size,5:F1} n:{fg.Count(),4} \"{sv}\""); } }

// SUMMARY
Console.WriteLine("\n" + new string('=', 80));
Console.WriteLine("SUMMARY");
Console.WriteLine(new string('=', 80));
for (int i = 1; i <= document.NumberOfPages; i++) {
  var page = document.GetPage(i);
  Console.WriteLine($"  Page {i}: {page.Letters.Count} letters, {page.GetWords().Count()} words"); }
var tl = Enumerable.Range(1, document.NumberOfPages).Sum(i => document.GetPage(i).Letters.Count);
if (tl == 0) {
  Console.WriteLine("\n  CONCLUSION: NO extractable text. OCR needed."); }
else if (tl < 20)
  Console.WriteLine("\n  CONCLUSION: Very little text found.");
else {
  Console.WriteLine("\n  CONCLUSION: Text IS extractable from this PDF!");
  Console.WriteLine("  Title block data can likely be programmatically parsed."); }
} catch (Exception ex) {
  Console.WriteLine($"\nERROR: {ex.GetType().Name}: {ex.Message}");
  Console.WriteLine($"\n{ex.StackTrace}"); }