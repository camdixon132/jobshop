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
app.MapGet("/api/documents/{id:int}", async (int id, ApplicationDbContext db) =>
{
    var doc = await db.MasterToolDocuments.FindAsync(id);
    if (doc == null || !File.Exists(doc.FilePath))
        return Results.NotFound();

    var contentType = Path.GetExtension(doc.FilePath).ToLowerInvariant() switch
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

    return Results.File(doc.FilePath, contentType, doc.FileName);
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

    // Batch lookup: ToolCode → MasterTool
    // PartNumbers may differ from ToolCodes (e.g. ToolCode="P20160WD", PartNumber="p20160wd3")
    // so we match where PartNumber starts with ToolCode (case-insensitive)
    var toolCodes = workOrders
        .Where(wo => wo.Tool != null)
        .Select(wo => wo.Tool.ToolCode.Trim())
        .Distinct()
        .ToList();

    // Load candidate MasterTools where PartNumber starts with any of our ToolCodes
    var allCandidates = await db.MasterTools.ToListAsync();
    var masterToolLookup = new Dictionary<string, MasterTool>(StringComparer.OrdinalIgnoreCase);
    foreach (var tc in toolCodes)
    {
        var match = allCandidates.FirstOrDefault(mt =>
            mt.PartNumber.Trim().StartsWith(tc, StringComparison.OrdinalIgnoreCase));
        if (match != null)
            masterToolLookup[tc] = match;
    }

    // Build model
    var model = new BladesPurchaseOrderModel
    {
        PoNumber = poNumber,
        WoParent = woParent,
        Date = DateTime.Now,
        Lines = workOrders.Select(wo =>
        {
            var toolCode = wo.Tool?.ToolCode?.Trim() ?? "";
            masterToolLookup.TryGetValue(toolCode, out var mt);
            return new BladesPurchaseOrderLine
            {
                WorkOrderNumber = wo.WorkOrderNumber,
                Quantity = wo.QuantityPlanned,
                ToolCode = toolCode,
                DieType = mt?.DieType ?? "",
                SteamGrooveCount = mt?.SteamGrooveCount,
                Revision = mt?.Revision ?? ""
            };
        }).ToList()
    };

    var logoPath = Path.Combine(env.WebRootPath, "images", "bt-logo.jpeg");
    var pdfBytes = BladesPurchaseOrderPdfService.GeneratePdf(model, logoPath);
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

    // Batch lookup: ToolCode → MasterTool (starts-with, case-insensitive)
    var toolCodes = workOrders
        .Where(wo => wo.Tool != null)
        .Select(wo => wo.Tool.ToolCode.Trim())
        .Distinct()
        .ToList();

    var allCandidates = await db.MasterTools.ToListAsync();
    var masterToolLookup = new Dictionary<string, MasterTool>(StringComparer.OrdinalIgnoreCase);
    foreach (var tc in toolCodes)
    {
        var match = allCandidates.FirstOrDefault(mt =>
            mt.PartNumber.Trim().StartsWith(tc, StringComparison.OrdinalIgnoreCase));
        if (match != null)
            masterToolLookup[tc] = match;
    }

    // Build model
    var model = new SbsmOrderModel
    {
        PoNumber = poNumber,
        WoNumber = woNumber,
        Date = DateTime.Now,
        DeliveryDate = workOrders.Where(wo => wo.DueDate.HasValue).Select(wo => wo.DueDate).FirstOrDefault(),
        Lines = workOrders.Select(wo =>
        {
            var toolCode = wo.Tool?.ToolCode?.Trim() ?? "";
            masterToolLookup.TryGetValue(toolCode, out var mt);

            // Format Size as X.XXX" Dia.  and Length as X.XXX"
            var size = mt?.StockOd != null ? $"{FormatFraction(mt.StockOd.Value)}\" Dia." : "";
            var length = mt?.StockLength != null ? $"{FormatFraction(mt.StockLength.Value)}\"" : "";

            // WO line number: strip WoParent prefix (e.g. "W120-1" → "120-1")
            var woLine = wo.WorkOrderNumber;
            if (!string.IsNullOrEmpty(woParent) && woLine.StartsWith(woParent + "-", StringComparison.OrdinalIgnoreCase))
                woLine = woNumber + "-" + woLine.Substring(woParent.Length + 1);

            return new SbsmOrderLine
            {
                Pieces = wo.QuantityPlanned,
                WoLineNumber = woLine,
                Grade = mt?.MaterialType ?? "H13",
                Size = size,
                Length = length
            };
        }).ToList()
    };

    var pdfBytes = SbsmOrderPdfService.GeneratePdf(model);
    var fileName = $"{poNumber} {woParent} SB PO.pdf".Trim();

    return Results.File(pdfBytes, "application/pdf", fileName);
});

// Download PDF for a persisted outbound purchase order
app.MapGet("/api/outbound-po/{id:int}/pdf", async (int id, ApplicationDbContext db) =>
{
    var po = await db.OutboundPurchaseOrders.FindAsync(id);
    if (po == null || po.PdfData == null || po.PdfData.Length == 0)
        return Results.NotFound("PO not found or has no PDF.");
    return Results.File(po.PdfData, "application/pdf", po.PdfFileName);
});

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

app.Run();