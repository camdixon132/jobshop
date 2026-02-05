using System.Text;
using System.Text.RegularExpressions;
using CncJobShop.Web.Models;
using UglyToad.PdfPig;

namespace CncJobShop.Web.Services
{
    public class PdfTitleBlockService
    {
        public TitleBlockData ExtractTitleBlock(string pdfPath)
        {
            var result = new TitleBlockData();

            using var document = PdfDocument.Open(pdfPath);
            if (document.NumberOfPages == 0)
                return result;

            var page = document.GetPage(1);
            if (page.Letters.Count == 0)
                return result;

            // Get all letters and reconstruct lines
            var allLines = ReconstructLines(page.Letters.ToList());
            var fullText = string.Join("\n", allLines);

            // Get title block region (bottom portion of page, right side)
            // The NAME field with the type is in the bottom-right area
            var titleBlockLetters = page.Letters
                .Where(l => l.Location.Y < page.Height * 0.18 && l.Location.X > page.Width * 0.55)
                .ToList();
            var titleBlockLines = ReconstructLines(titleBlockLetters);
            var titleBlockText = string.Join("\n", titleBlockLines);

            // Parse fields
            ParseTitleBlockFields(titleBlockText, fullText, allLines, result);

            return result;
        }

        private static List<string> ReconstructLines(List<UglyToad.PdfPig.Content.Letter> letters)
        {
            if (letters.Count == 0)
                return new List<string>();

            // Group letters by Y position (rounded to nearest unit)
            var yGroups = letters
                .GroupBy(l => Math.Round(l.Location.Y, 0))
                .OrderByDescending(g => g.Key);

            var lines = new List<string>();
            foreach (var group in yGroups)
            {
                var sb = new StringBuilder();
                double lastX = -999;

                foreach (var letter in group.OrderBy(l => l.Location.X))
                {
                    if (lastX > -999 && (letter.Location.X - lastX) > 3.0)
                        sb.Append(' ');

                    sb.Append(letter.Value);
                    lastX = letter.Location.X + letter.Width;
                }

                var line = sb.ToString().Trim();
                if (!string.IsNullOrEmpty(line))
                    lines.Add(line);
            }

            return lines;
        }

        private static void ParseTitleBlockFields(string titleBlockText, string fullText, List<string> allLines, TitleBlockData result)
        {
            // Combine for searching
            var searchText = titleBlockText + "\n" + fullText;

            // 1. PART NO. - Look for P-number pattern like P25927WD2, P25930WD3
            var partNoMatch = Regex.Match(searchText, @"\b(P\d{5}[A-Z]{2}\d)\b", RegexOptions.IgnoreCase);
            if (partNoMatch.Success)
            {
                result.PartNumber = partNoMatch.Groups[1].Value.Trim().ToUpperInvariant();
            }

            // 2. NAME - This is the type field like "DIE, FX FOR" or "DIE INSERT, K3 FOR"
            // It appears as a prominent line in the title block, often after the part number area
            // Look for patterns like "DIE, XX FOR" or "DIE INSERT, XX FOR" or "KO PIN, XX FOR" etc.
            var namePatterns = new[]
            {
                @"(DIE\s+INSERT,?\s+[A-Z0-9]+\s+FOR)",
                @"(DIE,?\s+[A-Z0-9]+\s+FOR)",
                @"(KO\s+PIN,?\s+[A-Z0-9]+\s+FOR)",
                @"(PUNCH,?\s+[A-Z0-9]+\s+FOR)",
                @"(INSERT,?\s+[A-Z0-9]+\s+FOR)",
                @"(MANDREL,?\s+[A-Z0-9]+\s+FOR)",
                @"(PLUG,?\s+[A-Z0-9]+\s+FOR)",
                @"(LINER,?\s+[A-Z0-9]+\s+FOR)",
            };

            foreach (var pattern in namePatterns)
            {
                var nameMatch = Regex.Match(searchText, pattern, RegexOptions.IgnoreCase);
                if (nameMatch.Success)
                {
                    result.Name = nameMatch.Groups[1].Value.Trim().ToUpperInvariant();
                    break;
                }
            }

            // If no match with "FOR" pattern, try simpler patterns
            if (string.IsNullOrEmpty(result.Name))
            {
                var simpleNameMatch = Regex.Match(searchText,
                    @"((?:DIE|KO\s*PIN|PUNCH|INSERT|MANDREL|PLUG|LINER)(?:\s+INSERT)?(?:,?\s+[A-Z][A-Z0-9]*)?)",
                    RegexOptions.IgnoreCase);
                if (simpleNameMatch.Success && simpleNameMatch.Groups[1].Value.Length > 3)
                {
                    result.Name = simpleNameMatch.Groups[1].Value.Trim().ToUpperInvariant();
                }
            }

            // 3. WHERE USED / GKN Drawing Number - Look for 8-digit number pattern
            // Format: "10524778" possibly followed by other text like ", SX8.1-37"
            var whereUsedMatch = Regex.Match(searchText, @"\b(\d{8})\b");
            if (whereUsedMatch.Success)
            {
                result.GknDrawingNumber = whereUsedMatch.Groups[1].Value.Trim();
            }

            // 4. MATERIAL - Look for H-13, H 13, H13 pattern
            var matMatch = Regex.Match(searchText, @"\b(H[\s\-]?13|D2|S7|A2|M2|CPM\s*\S+)\b", RegexOptions.IgnoreCase);
            if (matMatch.Success)
            {
                // Normalize to H13 (remove spaces/dashes)
                result.Material = Regex.Replace(matMatch.Groups[1].Value.Trim(), @"[\s\-]", "").ToUpperInvariant();
            }

            // 5. REVISION - Look for revision pattern in the revisions area
            // Usually "A1 NEW RELEASE" or similar
            var revMatch = Regex.Match(searchText,
                @"(?:^|\n)\s*([A-Z]\d?)\s+(?:NEW\s+RELEASE|ECN|INITIAL|REVISED)",
                RegexOptions.IgnoreCase | RegexOptions.Multiline);
            if (revMatch.Success)
            {
                result.Revision = revMatch.Groups[1].Value.Trim().ToUpperInvariant();
            }
        }
    }
}
