using CncJobShop.Infrastructure.Data;
using CncJobShop.Web.Services;
using Microsoft.EntityFrameworkCore;
using MudBlazor.Services;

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

// Seed the database with sample data
using (var scope = app.Services.CreateScope())
{
    var context = scope.ServiceProvider.GetRequiredService<ApplicationDbContext>();
    DbSeeder.SeedData(context);
}

app.Run();