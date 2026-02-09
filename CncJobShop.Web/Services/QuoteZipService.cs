using System.IO.Compression;
using System.Text.RegularExpressions;
using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using CncJobShop.Web.Models;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Services
{
    public class QuoteZipService
    {
        private readonly ApplicationDbContext _db;
        private readonly PdfTitleBlockService _pdfService;
        private readonly List<string> _log = new();

        public IReadOnlyList<string> Log => _log;

        public QuoteZipService(ApplicationDbContext db)
        {
            _db = db;
            _pdfService = new PdfTitleBlockService();
        }

        /// <summary>
        /// Extract a ZIP file and parse PDFs for title block data.
        /// Returns the list of extracted parts and the temp folder path.
        /// </summary>
        public async Task<(List<QuotePartExtraction> Parts, string TempFolder, List<string> Warnings)>
            ProcessZipFile(Stream zipStream, string fileName)
        {
            var warnings = new List<string>();
            var parts = new List<QuotePartExtraction>();

            // Extract to temp folder
            var tempFolder = Path.Combine(Path.GetTempPath(), "CncJobShop_Quote_" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(tempFolder);

            try
            {
                using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read))
                {
                    foreach (var entry in archive.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name)) continue; // skip directories

                        var destPath = Path.Combine(tempFolder, entry.Name);
                        entry.ExtractToFile(destPath, overwrite: true);
                    }
                }

                // Group files by base name (without extension, lowercase)
                var files = Directory.GetFiles(tempFolder);
                var fileGroups = files
                    .GroupBy(f => Path.GetFileNameWithoutExtension(f).ToLowerInvariant())
                    .ToDictionary(g => g.Key, g => g.ToList());

                // Load existing tools for duplicate detection
                var existingTools = await _db.Tools
                    .Include(t => t.PriceBreaks)
                    .ToListAsync();

                var toolLookup = existingTools.ToDictionary(
                    t => t.ToolCode.Trim().ToLowerInvariant(), t => t);
                var toolsByCodeDesc = existingTools
                    .OrderByDescending(t => t.ToolCode.Trim().Length)
                    .ToList();

                foreach (var (baseName, groupFiles) in fileGroups)
                {
                    var pdfFile = groupFiles.FirstOrDefault(f =>
                        Path.GetExtension(f).Equals(".pdf", StringComparison.OrdinalIgnoreCase));
                    var stpFile = groupFiles.FirstOrDefault(f =>
                        Path.GetExtension(f).Equals(".stp", StringComparison.OrdinalIgnoreCase)
                        || Path.GetExtension(f).Equals(".step", StringComparison.OrdinalIgnoreCase));
                    var satFile = groupFiles.FirstOrDefault(f =>
                        Path.GetExtension(f).Equals(".sat", StringComparison.OrdinalIgnoreCase));

                    if (pdfFile == null && stpFile == null && satFile == null)
                        continue; // skip non-tool files

                    var part = new QuotePartExtraction
                    {
                        RawFileName = baseName,
                        PdfFileName = pdfFile != null ? Path.GetFileName(pdfFile) : null,
                        StpFileName = stpFile != null ? Path.GetFileName(stpFile) : null,
                        SatFileName = satFile != null ? Path.GetFileName(satFile) : null,
                        Quantity = 1
                    };

                    // Extract title block from PDF if available
                    if (pdfFile != null)
                    {
                        try
                        {
                            var titleBlock = _pdfService.ExtractTitleBlock(pdfFile);
                            part.FullPartNumber = !string.IsNullOrEmpty(titleBlock.PartNumber)
                                ? titleBlock.PartNumber.ToUpperInvariant()
                                : baseName.ToUpperInvariant();
                            part.Type = titleBlock.Name; // NAME field becomes Type
                            part.Material = !string.IsNullOrEmpty(titleBlock.Material)
                                ? titleBlock.Material : "H13";
                            part.Revision = titleBlock.Revision;
                            part.GknDrawingNumber = titleBlock.GknDrawingNumber;
                        }
                        catch (Exception ex)
                        {
                            warnings.Add($"Could not parse PDF '{Path.GetFileName(pdfFile)}': {ex.Message}");
                            part.FullPartNumber = baseName.ToUpperInvariant();
                            part.Material = "H13";
                        }
                    }
                    else
                    {
                        part.FullPartNumber = baseName.ToUpperInvariant();
                        part.Material = "H13";
                    }

                    // Strip trailing revision digit: P25927WD2 -> P25927WD
                    part.ToolCode = StripTrailingRevisionDigit(part.FullPartNumber);

                    // Infer die type from suffix
                    part.InferredDieType = InferDieType(part.ToolCode);

                    // Check DB for duplicates (exact match, then prefix match)
                    var key = part.ToolCode.ToLowerInvariant();
                    if (toolLookup.TryGetValue(key, out var exactMatch))
                    {
                        part.ExistsInDatabase = true;
                        part.ExistingToolId = exactMatch.Id;
                        part.ExistingToolCode = exactMatch.ToolCode;
                        part.PastQuoteNumber = exactMatch.QuoteNumber;
                        part.PastQuoteDate = exactMatch.QuoteDate;
                        part.PastPriceBreaks = exactMatch.PriceBreaks
                            .Select(pb => new PriceBreakInfo { Quantity = pb.Quantity, Price = pb.Price })
                            .OrderBy(pb => pb.Quantity)
                            .ToList();
                        // Pre-fill dimensions from existing tool
                        part.FinishOdMm = exactMatch.FinishOdMm;
                        part.FinishLengthMm = exactMatch.FinishLengthMm;
                        part.SteamGrooveCount = exactMatch.SteamGrooveCount;
                        part.AdditionalFeatures = exactMatch.AdditionalFeatures;
                        if (string.IsNullOrEmpty(part.Type))
                            part.Type = exactMatch.Type ?? "";
                    }
                    else
                    {
                        // Prefix match: find existing tool whose code is a prefix of this part
                        var prefixMatch = toolsByCodeDesc.FirstOrDefault(t =>
                            key.StartsWith(t.ToolCode.Trim().ToLowerInvariant()));

                        if (prefixMatch != null)
                        {
                            part.ExistsInDatabase = true;
                            part.ExistingToolId = prefixMatch.Id;
                            part.ExistingToolCode = prefixMatch.ToolCode;
                            part.PastQuoteNumber = prefixMatch.QuoteNumber;
                            part.PastQuoteDate = prefixMatch.QuoteDate;
                            part.PastPriceBreaks = prefixMatch.PriceBreaks
                                .Select(pb => new PriceBreakInfo { Quantity = pb.Quantity, Price = pb.Price })
                                .OrderBy(pb => pb.Quantity)
                                .ToList();
                            // Pre-fill dimensions from existing tool
                            part.FinishOdMm = prefixMatch.FinishOdMm;
                            part.FinishLengthMm = prefixMatch.FinishLengthMm;
                            part.SteamGrooveCount = prefixMatch.SteamGrooveCount;
                            part.AdditionalFeatures = prefixMatch.AdditionalFeatures;
                            if (string.IsNullOrEmpty(part.Type))
                                part.Type = prefixMatch.Type ?? "";
                        }
                    }

                    parts.Add(part);
                }

                _log.Add($"Extracted {parts.Count} parts from ZIP '{fileName}'.");
            }
            catch (Exception ex)
            {
                warnings.Add($"Error processing ZIP: {ex.Message}");
                _log.Add($"ERROR: {ex.Message}");
            }

            return (parts, tempFolder, warnings);
        }

        /// <summary>
        /// Commit selected parts to the database, creating a Quote record, Tool records, and copying files.
        /// Returns (QuoteId, QuoteNumber, Created, Updated, Errors)
        /// </summary>
        public async Task<(int QuoteId, string QuoteNumber, int Created, int Updated, List<string> Errors)>
            CommitParts(List<QuotePartExtraction> parts, string tempFolder, string documentsBasePath,
                bool isKanban, string? quoteNumber, string? quotedBy, string? gknDrawingNumber,
                string? attentionTo = null, string? reference = null,
                string paymentTerms = "NET 45 Days", string leadTime = "6 weeks")
        {
            int created = 0;
            int updated = 0;
            var errors = new List<string>();

            var includedParts = parts.Where(p => p.Include).ToList();
            if (includedParts.Count == 0)
            {
                errors.Add("No parts selected for commit.");
                return (0, "", 0, 0, errors);
            }

            // Generate unique quote number if the provided one already exists
            var baseQuoteNumber = quoteNumber ?? $"Q-{DateTime.Now:yyyyMMdd-HHmmss}";
            var finalQuoteNumber = baseQuoteNumber;

            // Check if quote number already exists and generate a unique revision
            var existingQuote = await _db.Quotes.FirstOrDefaultAsync(q => q.QuoteNumber == finalQuoteNumber);
            if (existingQuote != null)
            {
                // Find all quotes that start with this base number to determine next revision
                var relatedQuotes = await _db.Quotes
                    .Where(q => q.QuoteNumber.StartsWith(baseQuoteNumber))
                    .Select(q => q.QuoteNumber)
                    .ToListAsync();

                int revision = 2;
                while (relatedQuotes.Contains($"{baseQuoteNumber}-R{revision}"))
                {
                    revision++;
                }
                finalQuoteNumber = $"{baseQuoteNumber}-R{revision}";
                _log.Add($"Quote number '{baseQuoteNumber}' already exists. Using '{finalQuoteNumber}' instead.");
            }

            // Create Quote record
            var quote = new Quote
            {
                QuoteNumber = finalQuoteNumber,
                QuoteDate = DateTime.UtcNow,
                QuotedBy = quotedBy,
                GknDrawingNumber = gknDrawingNumber ?? includedParts.FirstOrDefault()?.GknDrawingNumber,
                CustomerName = "GKN Driveline Americas",
                AttentionTo = attentionTo,
                Reference = reference,
                PaymentTerms = paymentTerms,
                LeadTime = leadTime,
                Status = "DRAFT",
                CreatedDate = DateTime.UtcNow
            };
            _db.Quotes.Add(quote);
            await _db.SaveChangesAsync();

            // Load material for cost calculations
            var h13Material = await _db.MaterialTypes.FirstOrDefaultAsync(m => m.Name == "H13");

            foreach (var part in includedParts)
            {
                try
                {
                    Tool tool;

                    // Normalize the tool code
                    var normalizedToolCode = part.ToolCode.Trim().ToUpperInvariant();

                    // Always do a fresh lookup by ToolCode to handle tools that may have been
                    // created since extraction or weren't matched during extraction
                    var existingTool = await _db.Tools
                        .FirstOrDefaultAsync(t => t.ToolCode.Trim().ToUpper() == normalizedToolCode);

                    _log.Add($"Processing {normalizedToolCode}: {(existingTool != null ? $"Found existing tool ID {existingTool.Id}" : "Creating new tool")}");

                    if (existingTool != null)
                    {
                        // Use existing tool - update quote fields
                        tool = existingTool;
                        tool.QuoteNumber = quote.QuoteNumber;
                        tool.QuoteDate = quote.QuoteDate;
                        tool.QuotedBy = quotedBy;
                        if (!string.IsNullOrEmpty(part.Revision))
                            tool.Revision = part.Revision;
                        if (!string.IsNullOrEmpty(part.Type))
                            tool.Type = part.Type;
                        if (!string.IsNullOrEmpty(part.InferredDieType))
                            tool.DieType = part.InferredDieType;
                        if (part.FinishOdMm.HasValue)
                            tool.FinishOdMm = part.FinishOdMm;
                        if (part.FinishLengthMm.HasValue)
                            tool.FinishLengthMm = part.FinishLengthMm;
                        if (part.SteamGrooveCount.HasValue)
                            tool.SteamGrooveCount = part.SteamGrooveCount;
                        if (!string.IsNullOrEmpty(part.AdditionalFeatures))
                            tool.AdditionalFeatures = part.AdditionalFeatures;
                        tool.LastModifiedDate = DateTime.UtcNow;

                        updated++;
                    }
                    else
                    {
                        // Create new tool - no existing tool with this ToolCode
                        tool = new Tool
                        {
                            ToolCode = part.ToolCode,
                            Description = $"{part.InferredDieType} - {part.GknDrawingNumber}".Trim(' ', '-'),
                            MaterialType = !string.IsNullOrEmpty(part.Material) ? part.Material : "H13",
                            Revision = !string.IsNullOrEmpty(part.Revision) ? part.Revision : null,
                            Type = !string.IsNullOrEmpty(part.Type) ? part.Type : null,
                            DieType = !string.IsNullOrEmpty(part.InferredDieType) ? part.InferredDieType : null,
                            FinishOdMm = part.FinishOdMm,
                            FinishLengthMm = part.FinishLengthMm,
                            SteamGrooveCount = part.SteamGrooveCount,
                            AdditionalFeatures = part.AdditionalFeatures,
                            QuoteNumber = quote.QuoteNumber,
                            QuoteDate = quote.QuoteDate,
                            QuotedBy = quotedBy,
                            IsActive = true,
                            IsKanban = isKanban,
                            MinStockPolicy = "ORDER",
                            MaxStock = 0,
                            CreatedDate = DateTime.UtcNow
                        };

                        _db.Tools.Add(tool);
                        created++;
                    }

                    await _db.SaveChangesAsync();

                    // Ensure QuotePriceBreaks has at least one entry (for backwards compatibility)
                    if (part.QuotePriceBreaks.Count == 0)
                    {
                        part.QuotePriceBreaks.Add(new PriceBreakInfo { Quantity = part.Quantity, Price = part.UnitPrice });
                    }

                    // Create QuoteLineItem (use first price break for legacy fields)
                    var firstPb = part.QuotePriceBreaks.FirstOrDefault();
                    var lineItem = new QuoteLineItem
                    {
                        QuoteId = quote.Id,
                        ToolId = tool.Id,
                        Quantity = firstPb?.Quantity ?? part.Quantity,
                        UnitPrice = firstPb?.Price ?? part.UnitPrice,
                        TotalMaterialCost = part.TotalMaterialCost,
                        CreatedDate = DateTime.UtcNow
                    };
                    _db.QuoteLineItems.Add(lineItem);
                    await _db.SaveChangesAsync(); // Save to get lineItem.Id

                    // Add all quote price breaks to the line item
                    foreach (var pb in part.QuotePriceBreaks.Where(p => p.Quantity > 0 && p.Price > 0))
                    {
                        var lineItemPriceBreak = new QuoteLineItemPriceBreak
                        {
                            QuoteLineItemId = lineItem.Id,
                            Quantity = pb.Quantity,
                            UnitPrice = pb.Price
                        };
                        _db.QuoteLineItemPriceBreaks.Add(lineItemPriceBreak);

                        // Also update the tool's master price breaks
                        var existingToolPriceBreak = await _db.ToolPriceBreaks
                            .FirstOrDefaultAsync(tpb => tpb.ToolId == tool.Id && tpb.Quantity == pb.Quantity);

                        if (existingToolPriceBreak != null)
                        {
                            // Update existing price break to the new quote price
                            existingToolPriceBreak.Price = pb.Price;
                        }
                        else
                        {
                            // Create new price break on the tool
                            var toolPriceBreak = new ToolPriceBreak
                            {
                                ToolId = tool.Id,
                                Quantity = pb.Quantity,
                                Price = pb.Price
                            };
                            _db.ToolPriceBreaks.Add(toolPriceBreak);
                        }
                    }

                    // Copy files to ToolDocuments/{ToolCode}/
                    var toolDocFolder = Path.Combine(documentsBasePath, tool.ToolCode);
                    Directory.CreateDirectory(toolDocFolder);

                    await CopyToolFile(tool, part.PdfFileName, tempFolder, toolDocFolder, "Blueprint");
                    await CopyToolFile(tool, part.StpFileName, tempFolder, toolDocFolder, "CAD");
                    await CopyToolFile(tool, part.SatFileName, tempFolder, toolDocFolder, "CAD");

                    await _db.SaveChangesAsync();
                }
                catch (Exception ex)
                {
                    // Include inner exception message for better debugging
                    var message = ex.InnerException?.Message ?? ex.Message;
                    errors.Add($"{part.ToolCode}: {message}");
                    _log.Add($"ERROR committing {part.ToolCode}: {message}");
                }
            }

            // Clean up temp folder
            try
            {
                if (Directory.Exists(tempFolder))
                    Directory.Delete(tempFolder, recursive: true);
            }
            catch
            {
                // Non-critical cleanup failure
            }

            _log.Add($"Committed Quote #{quote.QuoteNumber}: {created} tools created, {updated} tools updated, {errors.Count} errors.");
            return (quote.Id, quote.QuoteNumber, created, updated, errors);
        }

        private async Task CopyToolFile(Tool tool, string? fileName, string tempFolder,
            string toolDocFolder, string documentType)
        {
            if (string.IsNullOrEmpty(fileName)) return;

            var sourcePath = Path.Combine(tempFolder, fileName);
            if (!File.Exists(sourcePath)) return;

            var destPath = Path.Combine(toolDocFolder, fileName);
            File.Copy(sourcePath, destPath, overwrite: true);

            // Check for existing document record to avoid duplicates
            var existingDoc = await _db.ToolDocuments
                .FirstOrDefaultAsync(d => d.ToolId == tool.Id && d.FileName == fileName);

            if (existingDoc == null)
            {
                var doc = new ToolDocument
                {
                    ToolId = tool.Id,
                    FileName = fileName,
                    FilePath = Path.Combine(tool.ToolCode, fileName),
                    DocumentType = documentType,
                    Description = $"Imported from quote ZIP",
                    UploadDate = DateTime.UtcNow
                };
                _db.ToolDocuments.Add(doc);
            }
        }

        /// <summary>
        /// Strip trailing revision digit from a part number.
        /// P25927WD2 -> P25927WD, P25927WK3 -> P25927WK
        /// </summary>
        internal static string StripTrailingRevisionDigit(string partNumber)
        {
            if (string.IsNullOrEmpty(partNumber)) return partNumber;

            // Match pattern: ends with two letters followed by a digit
            var match = Regex.Match(partNumber, @"^(.+[A-Z]{2})\d$", RegexOptions.IgnoreCase);
            if (match.Success)
                return match.Groups[1].Value.ToUpperInvariant();

            return partNumber.ToUpperInvariant();
        }

        /// <summary>
        /// Infer die type from the two-letter suffix code.
        /// </summary>
        internal static string InferDieType(string toolCode)
        {
            if (string.IsNullOrEmpty(toolCode) || toolCode.Length < 3)
                return string.Empty;

            // Get the last two characters (the suffix)
            var suffix = toolCode[^2..].ToUpperInvariant();

            return suffix switch
            {
                "WD" => "Bottle Die",
                "WK" => "KO Pin",
                "WP" => "Punch",
                "WI" => "Insert",
                "WM" => "Mandrel",
                "WC" => "Carbide Insert",
                "WL" => "Liner",
                "DP" => "Draw Plug",
                "FP" => "Floating Plug",
                _ => string.Empty
            };
        }

        /// <summary>
        /// Calculate total material cost based on dimensions and material type.
        /// </summary>
        public static decimal? CalculateMaterialCost(decimal? finishOdMm, decimal? finishLengthMm,
            string? dieType, decimal stockCostPerLb, decimal heatTreatCostPerLb, decimal? bladesCost = null)
        {
            if (!finishOdMm.HasValue || !finishLengthMm.HasValue)
                return null;

            // Convert to inches
            var odIn = finishOdMm.Value / 25.4m;
            var lenIn = finishLengthMm.Value / 25.4m;

            // Calculate stock OD (round up)
            decimal stockOd;
            if (Math.Abs(finishOdMm.Value - 140.48m) < 0.1m)
                stockOd = 5.5m;
            else if (odIn >= 3m)
                stockOd = Math.Ceiling(odIn * 4m) / 4m;
            else
                stockOd = Math.Ceiling(odIn * 8m) / 8m;

            // Calculate stock length (round to nearest 1/8" + offset)
            var rounded = Math.Round(lenIn * 8m, MidpointRounding.AwayFromZero) / 8m;
            decimal stockLength;
            if (dieType?.Contains("Die", StringComparison.OrdinalIgnoreCase) == true)
                stockLength = rounded + 0.25m;
            else if (dieType?.Contains("KO", StringComparison.OrdinalIgnoreCase) == true ||
                     dieType?.Contains("Pin", StringComparison.OrdinalIgnoreCase) == true)
                stockLength = rounded + 2.0m;
            else if (dieType?.Contains("Insert", StringComparison.OrdinalIgnoreCase) == true ||
                     dieType?.Contains("Punch", StringComparison.OrdinalIgnoreCase) == true)
                stockLength = rounded + 1.5m;
            else
                stockLength = rounded + 0.25m; // default

            // Calculate weight: OD² × Length × 0.223
            var weight = stockOd * stockOd * stockLength * 0.223m;

            // Calculate costs
            var stockCost = weight * stockCostPerLb;
            var htCost = weight * heatTreatCostPerLb;
            var totalCost = stockCost + htCost + (bladesCost ?? 0m);

            return Math.Round(totalCost, 2);
        }
    }
}
