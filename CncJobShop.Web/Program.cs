using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using CncJobShop.Web.Models;
using CncJobShop.Web.Services;
using Microsoft.EntityFrameworkCore;
using MudBlazor.Services;
using QuestPDF.Infrastructure;

QuestPDF.Settings.License = LicenseType.Community;

var builder = WebApplication.CreateBuilder(args);

// Add DbContext for PostgreSQL
builder.Services.AddDbContext<ApplicationDbContext>(options =>
    options.UseNpgsql(builder.Configuration.GetConnectionString("DefaultConnection")));

// Add services to the container.
builder.Services.AddRazorComponents()
    .AddInteractiveServerComponents();

// Add MudBlazor services
builder.Services.AddMudServices();

// Add TabManager
builder.Services.AddScoped<TabManager>();

// Add authentication services
builder.Services.AddScoped<AuthService>();
builder.Services.AddScoped<UserStateService>();

var app = builder.Build();

// Handle --import command line argument
if (args.Contains("--import"))
{
    var excelPath = args.SkipWhile(a => a != "--import").Skip(1).FirstOrDefault();
    if (string.IsNullOrEmpty(excelPath))
    {
        // Default path
        var kanbanRoot = Path.GetDirectoryName(AppContext.BaseDirectory);
        // Walk up to find Kanban folder
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null && !File.Exists(Path.Combine(dir.FullName, "XFileGKNAutoTracker1.8.xlsx")))
            dir = dir.Parent;
        excelPath = dir != null
            ? Path.Combine(dir.FullName, "XFileGKNAutoTracker1.8.xlsx")
            : "XFileGKNAutoTracker1.8.xlsx";
    }

    Console.WriteLine($"Importing from: {excelPath}");
    using var scope = app.Services.CreateScope();
    var context = scope.ServiceProvider.GetRequiredService<ApplicationDbContext>();
    var importer = new ExcelImportService(context);
    var success = await importer.ImportFromExcel(excelPath);
    foreach (var msg in importer.Log)
        Console.WriteLine(msg);
    Console.WriteLine(success ? "IMPORT SUCCEEDED" : "IMPORT FAILED");
    return;
}

// Configure the HTTP request pipeline.
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error", createScopeForErrors: true);
    app.UseHsts();
}

app.UseHttpsRedirection();

app.UseStaticFiles();
app.UseAntiforgery();

app.MapRazorComponents<CncJobShop.Web.Components.App>()
    .AddInteractiveServerRenderMode();

// Serve master tool documents by ID
app.MapGet("/api/documents/{id:int}", async (int id, ApplicationDbContext db, IWebHostEnvironment env, IConfiguration config) =>
{
    var doc = await db.ToolDocuments.FindAsync(id);
    if (doc == null) return Results.NotFound();

    var fullPath = ResolveDocumentPath(doc.FilePath, env, config);
    if (!File.Exists(fullPath))
        return Results.NotFound();

    var contentType = Path.GetExtension(fullPath).ToLowerInvariant() switch
    {
        ".pdf" => "application/pdf",
        ".png" => "image/png",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".doc" => "application/msword",
        ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".xls" => "application/vnd.ms-excel",
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        _ => "application/octet-stream"
    };

    return Results.File(fullPath, contentType, doc.FileName);
});

// Generate Blades Purchase Order PDF from selected work order IDs
app.MapPost("/api/blades-po", async (int[] workOrderIds, ApplicationDbContext db, IWebHostEnvironment env) =>
{
    if (workOrderIds == null || workOrderIds.Length == 0)
        return Results.BadRequest("No work order IDs provided.");

    var workOrders = await db.WorkOrders
        .Include(wo => wo.Tool)
        .Where(wo => workOrderIds.Contains(wo.Id))
        .OrderBy(wo => wo.LineNumber)
        .ThenBy(wo => wo.WorkOrderNumber)
        .ToListAsync();

    if (workOrders.Count == 0)
        return Results.NotFound("No matching work orders found.");

    var first = workOrders.First();
    var poNumber = first.QbJobNumber ?? first.WoParent ?? "";
    var woParent = first.WoParent ?? "";

    // Build model — spec data is now directly on the Tool entity
    var model = new BladesPurchaseOrderModel
    {
        PoNumber = poNumber,
        WoParent = woParent,
        Date = DateTime.Now,
        Lines = workOrders.Select(wo =>
        {
            var itemPart = (wo.Tool?.IsKanban == true && !string.IsNullOrEmpty(wo.Tool?.QbJobNumber))
                ? $"{wo.Tool.QbJobNumber}{wo.WorkOrderNumber}"
                : wo.WorkOrderNumber;
            return new BladesPurchaseOrderLine
            {
                WorkOrderNumber = itemPart,
                Quantity = wo.QuantityPlanned,
                ToolCode = wo.Tool?.ToolCode?.Trim() ?? "",
                DieType = wo.Tool?.DieType ?? "",
                SteamGrooveCount = wo.Tool?.SteamGrooveCount,
                Revision = wo.Tool?.Revision ?? ""
            };
        }).ToList()
    };

    var logoPath = Path.Combine(env.WebRootPath, "images", "bt-logo.jpeg");
    var pdfBytes = BladesPurchaseOrderPdfService.GeneratePdf(model, null, logoPath);
    var fileName = $"{poNumber} {woParent} Blades PO.pdf".Trim();

    return Results.File(pdfBytes, "application/pdf", fileName);
});

// Generate SBSM Order Sheet PDF from selected work order IDs
app.MapPost("/api/sbsm-po", async (int[] workOrderIds, ApplicationDbContext db) =>
{
    if (workOrderIds == null || workOrderIds.Length == 0)
        return Results.BadRequest("No work order IDs provided.");

    var workOrders = await db.WorkOrders
        .Include(wo => wo.Tool)
        .Where(wo => workOrderIds.Contains(wo.Id))
        .OrderBy(wo => wo.LineNumber)
        .ThenBy(wo => wo.WorkOrderNumber)
        .ToListAsync();

    if (workOrders.Count == 0)
        return Results.NotFound("No matching work orders found.");

    var first = workOrders.First();
    var poNumber = first.QbJobNumber ?? first.WoParent ?? "";
    // WoParent is like "W120" — strip the "W" prefix for the WO# field
    var woParent = first.WoParent ?? "";
    var woNumber = woParent.StartsWith("W", StringComparison.OrdinalIgnoreCase)
        ? woParent.Substring(1) : woParent;

    // Build model — spec data is now directly on the Tool entity
    var model = new SbsmOrderModel
    {
        PoNumber = poNumber,
        WoNumber = woNumber,
        Date = DateTime.Now,
        DeliveryDate = workOrders.Where(wo => wo.DueDate.HasValue).Select(wo => wo.DueDate).FirstOrDefault(),
        Lines = workOrders.Select(wo =>
        {
            // Format Size as X.XXX" Dia.  and Length as X.XXX"
            var size = wo.Tool?.StockOd != null ? $"{FormatFraction(wo.Tool.StockOd.Value)}\" Dia." : "";
            var length = wo.Tool?.StockLength != null ? $"{FormatFraction(wo.Tool.StockLength.Value)}\"" : "";

            // For kanban orders: QB Number + WO#, otherwise strip WoParent prefix
            string woLine;
            if (wo.Tool?.IsKanban == true && !string.IsNullOrEmpty(wo.Tool?.QbJobNumber))
            {
                woLine = $"{wo.Tool.QbJobNumber}{wo.WorkOrderNumber}";
            }
            else
            {
                woLine = wo.WorkOrderNumber;
                if (!string.IsNullOrEmpty(woParent) && woLine.StartsWith(woParent + "-", StringComparison.OrdinalIgnoreCase))
                    woLine = woNumber + "-" + woLine.Substring(woParent.Length + 1);
            }

            return new SbsmOrderLine
            {
                Pieces = wo.QuantityPlanned,
                WoLineNumber = woLine,
                Grade = wo.Tool?.MaterialType ?? "H13",
                Size = size,
                Length = length
            };
        }).ToList()
    };

    var pdfBytes = SbsmOrderPdfService.GeneratePdf(model);
    var fileName = $"{poNumber} {woParent} SB PO.pdf".Trim();

    return Results.File(pdfBytes, "application/pdf", fileName);
});

// Download PDF for a persisted outbound purchase order (regenerated on-demand from stored data)
app.MapGet("/api/outbound-po/{id:int}/pdf", async (int id, ApplicationDbContext db, IWebHostEnvironment env) =>
{
    var po = await db.OutboundPurchaseOrders
        .Include(p => p.Lines.OrderBy(l => l.LineNumber))
        .FirstOrDefaultAsync(p => p.Id == id);

    if (po == null)
        return Results.NotFound("PO not found.");

    byte[] pdfBytes;
    string fileName;

    if (po.VendorType == "Blades")
    {
        // Build Blades PO model from stored line data
        var model = new BladesPurchaseOrderModel
        {
            PoNumber = po.PoNumber,
            WoParent = "", // Not needed for display
            Date = po.CreatedDate.ToLocalTime(),
            Lines = po.Lines.Select(line => new BladesPurchaseOrderLine
            {
                WorkOrderNumber = line.WorkOrderNumber,
                Quantity = line.Quantity,
                ToolCode = line.ToolCode,
                DieType = line.DieType ?? "",
                SteamGrooveCount = line.SteamGrooveCount,
                Revision = line.Revision ?? ""
            }).ToList()
        };

        var logoPath = Path.Combine(env.WebRootPath, "images", "bt-logo.jpeg");
        pdfBytes = BladesPurchaseOrderPdfService.GeneratePdf(model, null, logoPath);
        fileName = $"{po.PoNumber} Blades PO.pdf";
    }
    else if (po.VendorType == "SBSM")
    {
        // Build SBSM PO model from stored line data
        var model = new SbsmOrderModel
        {
            PoNumber = po.PoNumber,
            WoNumber = "", // Extracted from first line if needed
            Date = po.CreatedDate.ToLocalTime(),
            DeliveryDate = null,
            Lines = po.Lines.Select(line => new SbsmOrderLine
            {
                Pieces = line.Quantity,
                WoLineNumber = line.WorkOrderNumber,
                Grade = line.MaterialType ?? "H13",
                Size = line.StockOd.HasValue ? $"{FormatFraction(line.StockOd.Value)}\" Dia." : "",
                Length = line.StockLength.HasValue ? $"{FormatFraction(line.StockLength.Value)}\"" : ""
            }).ToList()
        };

        pdfBytes = SbsmOrderPdfService.GeneratePdf(model);
        fileName = $"{po.PoNumber} SBSM PO.pdf";
    }
    else
    {
        return Results.BadRequest($"Unknown vendor type: {po.VendorType}");
    }

    return Results.File(pdfBytes, "application/pdf", fileName);
});

// Generate Quote PDF by quote ID
app.MapGet("/api/quotes/{id:int}/pdf", async (int id, ApplicationDbContext db, IWebHostEnvironment env) =>
{
    var quote = await db.Quotes
        .Include(q => q.LineItems)
            .ThenInclude(li => li.Tool)
        .Include(q => q.LineItems)
            .ThenInclude(li => li.PriceBreaks)
        .FirstOrDefaultAsync(q => q.Id == id);

    if (quote == null)
        return Results.NotFound("Quote not found.");

    // Build tool groups with price tiers
    var toolGroups = quote.LineItems.Select(li =>
    {
        var tool = li.Tool;
        var description = QuotePdfService.BuildDescription(
            tool?.Type,
            tool?.MaterialType,
            tool?.DieType,
            tool?.SteamGrooveCount,
            tool?.Revision);

        var priceTiers = new List<QuotePdfPriceTier>();

        // Use the line item's price breaks (specific to this quote)
        if (li.PriceBreaks != null && li.PriceBreaks.Any())
        {
            var orderedBreaks = li.PriceBreaks.OrderBy(pb => pb.Quantity).ToList();
            for (int i = 0; i < orderedBreaks.Count; i++)
            {
                var pb = orderedBreaks[i];
                priceTiers.Add(new QuotePdfPriceTier
                {
                    QuantityDisplay = pb.Quantity.ToString(),
                    Quantity = pb.Quantity,
                    UnitPrice = pb.UnitPrice,
                    ExtendedPrice = pb.Quantity * pb.UnitPrice,
                    IsFirstTier = i == 0
                });
            }
        }
        else
        {
            // Fallback to legacy single qty/price on line item (for older quotes)
            priceTiers.Add(new QuotePdfPriceTier
            {
                QuantityDisplay = li.Quantity.ToString(),
                Quantity = li.Quantity,
                UnitPrice = li.UnitPrice,
                ExtendedPrice = li.Quantity * li.UnitPrice,
                IsFirstTier = true
            });
        }

        return new QuotePdfToolGroup
        {
            ToolCode = tool?.ToolCode ?? "",
            Description = description,
            LeadTime = quote.LeadTime ?? "6 weeks",
            PriceTiers = priceTiers
        };
    }).ToList();

    var model = new QuotePdfModel
    {
        QuoteNumber = quote.QuoteNumber,
        QuoteDate = quote.QuoteDate.ToLocalTime(),
        QuotedBy = quote.QuotedBy ?? "",
        CustomerName = quote.CustomerName ?? "GKN Driveline Americas",
        AttentionTo = quote.AttentionTo,
        Reference = quote.Reference,
        PaymentTerms = quote.PaymentTerms ?? "NET 45 Days",
        LeadTime = quote.LeadTime ?? "6 weeks",
        Notes = quote.Notes,
        ToolGroups = toolGroups
    };

    var logoPath = Path.Combine(env.WebRootPath, "images", "bt-logo.jpeg");
    var pdfBytes = QuotePdfService.GeneratePdf(model, null, logoPath);
    var fileName = $"Quote {quote.QuoteNumber}.pdf";

    return Results.File(pdfBytes, "application/pdf", fileName);
});

// Helper: resolve a stored document path (relative or absolute) to a full filesystem path
static string ResolveDocumentPath(string storedPath, IWebHostEnvironment env, IConfiguration config)
{
    // If already absolute, use as-is (backwards compat for any unconverted records)
    if (Path.IsPathRooted(storedPath))
        return storedPath;

    var basePath = config["DocumentsBasePath"] ?? "ToolDocuments";
    if (!Path.IsPathRooted(basePath))
    {
        var kanbanRoot = Directory.GetParent(env.ContentRootPath)?.FullName ?? env.ContentRootPath;
        basePath = Path.Combine(kanbanRoot, basePath);
    }
    return Path.Combine(basePath, storedPath);
}

// Helper: format decimal as clean fraction-friendly string (e.g. 4.5, 8.5, 5.25)
static string FormatFraction(decimal value)
{
    // If it's a whole number, no decimal
    if (value == Math.Truncate(value))
        return ((int)value).ToString();
    // Otherwise show minimal decimal places
    var s = value.ToString("0.####");
    return s;
}

// Seed the database with sample data
using (var scope = app.Services.CreateScope())
{
    var context = scope.ServiceProvider.GetRequiredService<ApplicationDbContext>();
    DbSeeder.SeedData(context);
}

// Load stock calculation standards into cache
using (var scope = app.Services.CreateScope())
{
    var context = scope.ServiceProvider.GetRequiredService<ApplicationDbContext>();
    await StockCalculationCache.LoadAsync(context);
}

app.Run();