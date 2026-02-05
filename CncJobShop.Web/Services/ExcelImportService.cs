using ClosedXML.Excel;
using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Services
{
    public class ExcelImportService
    {
        private readonly ApplicationDbContext _db;
        private readonly string? _documentsBasePath;
        private readonly List<string> _log = new();

        public IReadOnlyList<string> Log => _log;

        public ExcelImportService(ApplicationDbContext db, string? documentsBasePath = null)
        {
            _db = db;
            _documentsBasePath = documentsBasePath;
        }

        public async Task<bool> ImportFromExcel(string filePath)
        {
            try
            {
                using var workbook = new XLWorkbook(filePath);

                // Clear existing data in reverse FK order
                _log.Add("Clearing existing data...");
                _db.MilkRunItems.RemoveRange(_db.MilkRunItems);
                _db.WOFlowEvents.RemoveRange(_db.WOFlowEvents);
                _db.Allocations.RemoveRange(_db.Allocations);
                _db.InventoryLines.RemoveRange(_db.InventoryLines);
                _db.ReleaseLineItems.RemoveRange(_db.ReleaseLineItems);
                _db.WorkOrders.RemoveRange(_db.WorkOrders);
                _db.Releases.RemoveRange(_db.Releases);
                _db.PurchaseOrders.RemoveRange(_db.PurchaseOrders);
                _db.Tools.RemoveRange(_db.Tools);
                await _db.SaveChangesAsync();
                _log.Add("Cleared all existing data.");

                // Step 1: Import Tools
                var toolLookup = await ImportTools(workbook);

                // Step 2: Import Purchase Orders (from unique QB Job numbers)
                var poLookup = await ImportPurchaseOrders(workbook);

                // Step 3: Import Releases and Line Items
                var (releaseLookup, lineItemLookup) = await ImportReleases(workbook, poLookup, toolLookup);

                // Step 4: Import Work Orders (active + archived)
                var woLookup = await ImportWorkOrders(workbook, toolLookup);

                // Step 5: Import Allocations
                await ImportAllocations(workbook, lineItemLookup, woLookup, toolLookup);

                // Step 6: Import WOFlow Events
                await ImportWOFlowEvents(workbook, toolLookup, releaseLookup, woLookup);

                // Step 7: Import Inventory
                await ImportInventory(workbook, toolLookup);

                _log.Add("Import complete!");
                return true;
            }
            catch (Exception ex)
            {
                _log.Add($"IMPORT FAILED: {ex.Message}");
                _log.Add(ex.StackTrace ?? "");
                return false;
            }
        }

        private async Task<Dictionary<string, Tool>> ImportTools(XLWorkbook workbook)
        {
            var ws = workbook.Worksheet("Tool Master");
            var lookup = new Dictionary<string, Tool>(StringComparer.OrdinalIgnoreCase);
            int count = 0;

            foreach (var row in ws.RowsUsed().Skip(1)) // Skip header
            {
                var toolCode = row.Cell(1).GetString().Trim();
                if (string.IsNullOrEmpty(toolCode)) continue;
                if (lookup.ContainsKey(toolCode))
                {
                    _log.Add($"WARNING: Duplicate tool '{toolCode}', skipping duplicate row.");
                    continue;
                }

                var description = row.Cell(2).GetString().Trim();
                var kanbanClass = row.Cell(3).GetString().Trim();
                var jobNumber = row.Cell(4).GetString().Trim();
                var minPolicy = row.Cell(5).GetString().Trim();
                var maxStr = row.Cell(6).GetString().Trim();
                var status = row.Cell(12).GetString().Trim();
                var qbJob = row.Cell(15).GetString().Trim();

                int maxStock = 0;
                if (int.TryParse(maxStr, out int parsed))
                    maxStock = parsed;

                // Use JobNumber from column D, fallback to QB Job
                if (string.IsNullOrEmpty(jobNumber))
                    jobNumber = qbJob;

                var tool = new Tool
                {
                    ToolCode = toolCode,
                    Description = description,
                    KanbanCardClass = string.IsNullOrEmpty(kanbanClass) ? null : kanbanClass,
                    JobNumber = string.IsNullOrEmpty(jobNumber) ? null : jobNumber,
                    QbJobNumber = string.IsNullOrEmpty(qbJob) ? null : qbJob,
                    MinStockPolicy = string.IsNullOrEmpty(minPolicy) ? "0" : minPolicy,
                    MaxStock = maxStock,
                    IsActive = !status.Equals("inactive", StringComparison.OrdinalIgnoreCase)
                };

                _db.Tools.Add(tool);
                lookup[toolCode] = tool;
                count++;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {count} tools.");
            return lookup;
        }

        private async Task<Dictionary<string, PurchaseOrder>> ImportPurchaseOrders(XLWorkbook workbook)
        {
            // Collect unique QB Job numbers from Releases and Work Orders sheets
            var jobNumbers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (workbook.TryGetWorksheet("Releases", out var relWs))
            {
                foreach (var row in relWs.RowsUsed().Skip(1))
                {
                    var job = row.Cell(3).GetString().Trim(); // QB Job #
                    if (!string.IsNullOrEmpty(job))
                        jobNumbers.Add(job);
                }
            }

            if (workbook.TryGetWorksheet("Work Orders", out var woWs))
            {
                foreach (var row in woWs.RowsUsed().Skip(1))
                {
                    var job = row.Cell(16).GetString().Trim(); // QB Job #
                    if (!string.IsNullOrEmpty(job))
                        jobNumbers.Add(job);
                }
            }

            var lookup = new Dictionary<string, PurchaseOrder>(StringComparer.OrdinalIgnoreCase);

            foreach (var jobNum in jobNumbers.OrderBy(j => j))
            {
                var po = new PurchaseOrder
                {
                    QbNumber = jobNum,
                    CustomerName = "GKN Automotive",
                    ValidFrom = new DateTime(2024, 1, 1, 0, 0, 0, DateTimeKind.Utc),
                    ValidUntil = new DateTime(2026, 12, 31, 0, 0, 0, DateTimeKind.Utc),
                    Status = "ACTIVE",
                    Notes = $"QB Job #{jobNum}",
                    CreatedDate = DateTime.UtcNow
                };
                _db.PurchaseOrders.Add(po);
                lookup[jobNum] = po;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {lookup.Count} purchase orders (QB Jobs: {string.Join(", ", jobNumbers.OrderBy(j => j))}).");
            return lookup;
        }

        private async Task<(Dictionary<string, Release>, Dictionary<string, ReleaseLineItem>)> ImportReleases(
            XLWorkbook workbook,
            Dictionary<string, PurchaseOrder> poLookup,
            Dictionary<string, Tool> toolLookup)
        {
            var releaseLookup = new Dictionary<string, Release>(StringComparer.OrdinalIgnoreCase);
            var lineItemLookup = new Dictionary<string, ReleaseLineItem>(StringComparer.OrdinalIgnoreCase);

            if (!workbook.TryGetWorksheet("Releases", out var ws))
            {
                _log.Add("WARNING: No 'Releases' sheet found.");
                return (releaseLookup, lineItemLookup);
            }

            // First pass: group rows by Release ID to create Release records
            var releaseGroups = new Dictionary<string, List<IXLRow>>(StringComparer.OrdinalIgnoreCase);

            foreach (var row in ws.RowsUsed().Skip(1))
            {
                var releaseId = row.Cell(1).GetString().Trim();
                if (string.IsNullOrEmpty(releaseId)) continue;

                if (!releaseGroups.ContainsKey(releaseId))
                    releaseGroups[releaseId] = new List<IXLRow>();
                releaseGroups[releaseId].Add(row);
            }

            // Create Release records
            foreach (var (releaseId, rows) in releaseGroups)
            {
                var firstRow = rows[0];
                var qbJob = firstRow.Cell(3).GetString().Trim();
                var releaseDateVal = firstRow.Cell(2).Value;
                var dueDateVal = firstRow.Cell(6).Value;

                DateTime releaseDate = ParseDate(releaseDateVal) ?? DateTime.UtcNow;
                DateTime dueDate = ParseDate(dueDateVal) ?? releaseDate.AddDays(56);

                if (!poLookup.TryGetValue(qbJob, out var po))
                {
                    _log.Add($"WARNING: QB Job '{qbJob}' not found for release {releaseId}, skipping.");
                    continue;
                }

                // Determine overall status from line items
                var statuses = rows.Select(r => r.Cell(9).GetString().Trim()).ToList();
                string releaseStatus;
                if (statuses.All(s => s.Equals("Shipped", StringComparison.OrdinalIgnoreCase)))
                    releaseStatus = "FULFILLED";
                else if (statuses.Any(s => s.Equals("Shipped", StringComparison.OrdinalIgnoreCase)))
                    releaseStatus = "PARTIAL";
                else
                    releaseStatus = "OPEN";

                var release = new Release
                {
                    PurchaseOrderId = po.Id,
                    ReleaseNumber = releaseId,
                    ReleaseDate = DateTime.SpecifyKind(releaseDate, DateTimeKind.Utc),
                    DueDate = DateTime.SpecifyKind(dueDate, DateTimeKind.Utc),
                    Status = releaseStatus,
                    CreatedDate = DateTime.SpecifyKind(releaseDate, DateTimeKind.Utc)
                };

                _db.Releases.Add(release);
                releaseLookup[releaseId] = release;
            }

            await _db.SaveChangesAsync();

            // Create ReleaseLineItems
            int lineCount = 0;
            foreach (var (releaseId, rows) in releaseGroups)
            {
                if (!releaseLookup.TryGetValue(releaseId, out var release))
                    continue;

                foreach (var row in rows)
                {
                    var toolCode = row.Cell(4).GetString().Trim();
                    var qtyStr = row.Cell(5).GetString().Trim();

                    if (!toolLookup.TryGetValue(toolCode, out var tool))
                    {
                        _log.Add($"WARNING: Tool '{toolCode}' not found for release {releaseId}, skipping line.");
                        continue;
                    }

                    int qty = 0;
                    int.TryParse(qtyStr, out qty);

                    var lineItem = new ReleaseLineItem
                    {
                        ReleaseId = release.Id,
                        ToolId = tool.Id,
                        QuantityOrdered = qty,
                        CreatedDate = release.CreatedDate
                    };

                    _db.ReleaseLineItems.Add(lineItem);

                    // Key for allocation lookup: "ReleaseID|ToolCode"
                    var relToolKey = $"{releaseId}|{toolCode}";
                    lineItemLookup[relToolKey] = lineItem;
                    lineCount++;
                }
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {releaseLookup.Count} releases with {lineCount} line items.");
            return (releaseLookup, lineItemLookup);
        }

        private async Task<Dictionary<string, WorkOrder>> ImportWorkOrders(
            XLWorkbook workbook,
            Dictionary<string, Tool> toolLookup)
        {
            var woLookup = new Dictionary<string, WorkOrder>(StringComparer.OrdinalIgnoreCase);
            int count = 0;

            // Import active work orders
            // Columns: 1=WO Parent, 2=Line#, 3=WO, 4=Tool, 5=WO Qty, 6=Status,
            //          7=Order Type, 8-12=calculated, 13=WO Date, 14=Due Date,
            //          15=Alt.#, 16=QB Job#, 17=Stage, 18=Stage Date, 19=Done Date
            if (workbook.TryGetWorksheet("Work Orders", out var ws))
            {
                foreach (var row in ws.RowsUsed().Skip(1))
                {
                    var woNumber = row.Cell(3).GetString().Trim();
                    var toolCode = row.Cell(4).GetString().Trim();
                    if (string.IsNullOrEmpty(woNumber) || string.IsNullOrEmpty(toolCode)) continue;

                    if (!toolLookup.TryGetValue(toolCode, out var tool))
                    {
                        _log.Add($"WARNING: Tool '{toolCode}' not found for WO {woNumber}, skipping.");
                        continue;
                    }

                    var woParent = row.Cell(1).GetString().Trim();
                    var lineNumStr = row.Cell(2).GetString().Trim();
                    var qtyStr = row.Cell(5).GetString().Trim();
                    var status = row.Cell(6).GetString().Trim();
                    var orderType = row.Cell(7).GetString().Trim();
                    var woDateVal = row.Cell(13).Value;
                    var dueDateVal = row.Cell(14).Value;
                    var altNumber = row.Cell(15).GetString().Trim();
                    var qbJob = row.Cell(16).GetString().Trim();
                    var stage = row.Cell(17).GetString().Trim();
                    var stageDateVal = row.Cell(18).Value;
                    var doneDateVal = row.Cell(19).Value;

                    int qty = 0;
                    int.TryParse(qtyStr, out qty);
                    int? lineNum = int.TryParse(lineNumStr, out int ln) ? ln : null;

                    DateTime woDate = ParseDate(woDateVal) ?? DateTime.UtcNow;
                    DateTime? dueDate = ParseDate(dueDateVal);
                    DateTime? stageDate = ParseDate(stageDateVal);
                    DateTime? doneDate = ParseDate(doneDateVal);

                    var wo = new WorkOrder
                    {
                        WorkOrderNumber = woNumber,
                        ToolId = tool.Id,
                        QuantityPlanned = qty,
                        CreatedDate = DateTime.SpecifyKind(woDate, DateTimeKind.Utc),
                        Status = MapWoStatus(status),
                        WoParent = string.IsNullOrEmpty(woParent) ? null : woParent,
                        LineNumber = lineNum,
                        OrderType = string.IsNullOrEmpty(orderType) ? null : orderType,
                        DueDate = dueDate.HasValue ? DateTime.SpecifyKind(dueDate.Value, DateTimeKind.Utc) : null,
                        AltNumber = string.IsNullOrEmpty(altNumber) ? null : altNumber,
                        QbJobNumber = string.IsNullOrEmpty(qbJob) ? null : qbJob,
                        Stage = string.IsNullOrEmpty(stage) ? null : stage,
                        StageDate = stageDate.HasValue ? DateTime.SpecifyKind(stageDate.Value, DateTimeKind.Utc) : null,
                        DoneDate = doneDate.HasValue ? DateTime.SpecifyKind(doneDate.Value, DateTimeKind.Utc) : null
                    };

                    _db.WorkOrders.Add(wo);
                    woLookup[woNumber] = wo;
                    count++;
                }
            }

            // Import archived work orders
            // Columns: 1=WO Parent, 2=Line#, 3=WO, 4=Tool, 5=WO Qty, 6=Status,
            //          7=Order Type, 8-10=calculated, 11=WO Date, 12=Due Date,
            //          13=Alt.#, 14=QB Job#, 15=calculated, 16=Stage, 17=Stage Date,
            //          18=Stage Notes, 19=Outside Vendor, 20=Done Disposition, 21=Done Date
            if (workbook.TryGetWorksheet("Work Orders_Archive", out var archWs))
            {
                foreach (var row in archWs.RowsUsed().Skip(1))
                {
                    var woNumber = row.Cell(3).GetString().Trim();
                    var toolCode = row.Cell(4).GetString().Trim();
                    if (string.IsNullOrEmpty(woNumber) || string.IsNullOrEmpty(toolCode)) continue;
                    if (woLookup.ContainsKey(woNumber)) continue;

                    if (!toolLookup.TryGetValue(toolCode, out var tool))
                    {
                        _log.Add($"WARNING: Tool '{toolCode}' not found for archived WO {woNumber}, skipping.");
                        continue;
                    }

                    var woParent = row.Cell(1).GetString().Trim();
                    var lineNumStr = row.Cell(2).GetString().Trim();
                    var qtyStr = row.Cell(5).GetString().Trim();
                    var status = row.Cell(6).GetString().Trim();
                    var orderType = row.Cell(7).GetString().Trim();
                    var woDateVal = row.Cell(11).Value;
                    var dueDateVal = row.Cell(12).Value;
                    var altNumber = row.Cell(13).GetString().Trim();
                    var qbJob = row.Cell(14).GetString().Trim();
                    var stage = row.Cell(16).GetString().Trim();
                    var stageDateVal = row.Cell(17).Value;
                    var stageNotes = row.Cell(18).GetString().Trim();
                    var outsideVendor = row.Cell(19).GetString().Trim();
                    var doneDisposition = row.Cell(20).GetString().Trim();
                    var doneDateVal = row.Cell(21).Value;

                    int qty = 0;
                    int.TryParse(qtyStr, out qty);
                    int? lineNum = int.TryParse(lineNumStr, out int ln) ? ln : null;

                    DateTime woDate = ParseDate(woDateVal) ?? DateTime.UtcNow;
                    DateTime? dueDate = ParseDate(dueDateVal);
                    DateTime? stageDate = ParseDate(stageDateVal);
                    DateTime? doneDate = ParseDate(doneDateVal);

                    var wo = new WorkOrder
                    {
                        WorkOrderNumber = woNumber,
                        ToolId = tool.Id,
                        QuantityPlanned = qty,
                        CreatedDate = DateTime.SpecifyKind(woDate, DateTimeKind.Utc),
                        Status = "COMPLETED",
                        WoParent = string.IsNullOrEmpty(woParent) ? null : woParent,
                        LineNumber = lineNum,
                        OrderType = string.IsNullOrEmpty(orderType) ? null : orderType,
                        DueDate = dueDate.HasValue ? DateTime.SpecifyKind(dueDate.Value, DateTimeKind.Utc) : null,
                        AltNumber = string.IsNullOrEmpty(altNumber) ? null : altNumber,
                        QbJobNumber = string.IsNullOrEmpty(qbJob) ? null : qbJob,
                        Stage = string.IsNullOrEmpty(stage) ? null : stage,
                        StageDate = stageDate.HasValue ? DateTime.SpecifyKind(stageDate.Value, DateTimeKind.Utc) : null,
                        StageNotes = string.IsNullOrEmpty(stageNotes) ? null : stageNotes,
                        OutsideVendor = string.IsNullOrEmpty(outsideVendor) ? null : outsideVendor,
                        DoneDisposition = string.IsNullOrEmpty(doneDisposition) ? null : doneDisposition,
                        DoneDate = doneDate.HasValue ? DateTime.SpecifyKind(doneDate.Value, DateTimeKind.Utc) : null,
                        Notes = "Archived"
                    };

                    _db.WorkOrders.Add(wo);
                    woLookup[woNumber] = wo;
                    count++;
                }
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {count} work orders ({woLookup.Count} unique).");
            return woLookup;
        }

        private async Task ImportAllocations(
            XLWorkbook workbook,
            Dictionary<string, ReleaseLineItem> lineItemLookup,
            Dictionary<string, WorkOrder> woLookup,
            Dictionary<string, Tool> toolLookup)
        {
            if (!workbook.TryGetWorksheet("Allocations", out var ws))
            {
                _log.Add("WARNING: No 'Allocations' sheet found.");
                return;
            }

            int count = 0;
            foreach (var row in ws.RowsUsed().Skip(1))
            {
                var releaseId = row.Cell(1).GetString().Trim();
                var woNumber = row.Cell(2).GetString().Trim();
                var toolCode = row.Cell(3).GetString().Trim();
                var qtyStr = row.Cell(4).GetString().Trim();
                var allocDateVal = row.Cell(5).Value;
                var notes = row.Cell(6).GetString().Trim();

                if (string.IsNullOrEmpty(releaseId) || string.IsNullOrEmpty(toolCode)) continue;

                int qty = 0;
                if (!int.TryParse(qtyStr, out qty) || qty == 0) continue;

                // Find the ReleaseLineItem by RelToolKey
                var relToolKey = $"{releaseId}|{toolCode}";
                if (!lineItemLookup.TryGetValue(relToolKey, out var lineItem))
                {
                    _log.Add($"WARNING: Release line '{relToolKey}' not found for allocation, skipping.");
                    continue;
                }

                if (!toolLookup.TryGetValue(toolCode, out var tool))
                    continue;

                DateTime allocDate = ParseDate(allocDateVal) ?? DateTime.UtcNow;

                // Determine source type from notes
                bool isInventory = notes.Contains("INV", StringComparison.OrdinalIgnoreCase);
                string sourceType = isInventory ? "INVENTORY" : "WIP";
                string allocWoNumber = isInventory ? "INV" : woNumber;

                var allocation = new Allocation
                {
                    ReleaseLineItemId = lineItem.Id,
                    ToolId = tool.Id,
                    WorkOrderNumber = allocWoNumber,
                    SourceType = sourceType,
                    Quantity = qty,
                    AllocatedDate = DateTime.SpecifyKind(allocDate, DateTimeKind.Utc),
                    Notes = notes
                };

                // Link to WorkOrder if WIP
                if (sourceType == "WIP" && woLookup.TryGetValue(woNumber, out var wo))
                {
                    allocation.WorkOrderId = wo.Id;
                }

                _db.Allocations.Add(allocation);
                count++;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {count} allocations.");
        }

        private async Task ImportWOFlowEvents(
            XLWorkbook workbook,
            Dictionary<string, Tool> toolLookup,
            Dictionary<string, Release> releaseLookup,
            Dictionary<string, WorkOrder> woLookup)
        {
            if (!workbook.TryGetWorksheet("WOFlow", out var ws))
            {
                _log.Add("WARNING: No 'WOFlow' sheet found.");
                return;
            }

            int count = 0;
            foreach (var row in ws.RowsUsed().Skip(1))
            {
                var timestampVal = row.Cell(1).Value;
                var userId = row.Cell(2).GetString().Trim();
                var woNumber = row.Cell(3).GetString().Trim();
                var toolCode = row.Cell(4).GetString().Trim();
                var eventType = row.Cell(5).GetString().Trim();
                var method = row.Cell(6).GetString().Trim();
                var releaseId = row.Cell(7).GetString().Trim();
                var qtyStr = row.Cell(8).GetString().Trim();
                var notes = row.Cell(9).GetString().Trim();

                if (string.IsNullOrEmpty(woNumber) || string.IsNullOrEmpty(toolCode)) continue;

                int qty = 0;
                if (!int.TryParse(qtyStr, out qty) || qty == 0) continue;

                if (!toolLookup.TryGetValue(toolCode, out var tool)) continue;

                DateTime timestamp = ParseDate(timestampVal) ?? DateTime.UtcNow;

                // Map method
                string? mappedMethod = null;
                if (method.Contains("UPS", StringComparison.OrdinalIgnoreCase))
                    mappedMethod = "UPS_NDA";
                else if (method.Contains("Milk", StringComparison.OrdinalIgnoreCase))
                    mappedMethod = "MILK_RUN";
                else if (eventType.Equals("Inventory", StringComparison.OrdinalIgnoreCase))
                    mappedMethod = null;

                var flowEvent = new WOFlowEvent
                {
                    EventType = eventType,
                    WorkOrderNumber = woNumber,
                    ToolId = tool.Id,
                    Quantity = qty,
                    Method = mappedMethod,
                    Timestamp = DateTime.SpecifyKind(timestamp, DateTimeKind.Utc),
                    UserId = userId,
                    Notes = notes,
                    ReleaseNumber = string.IsNullOrEmpty(releaseId) ? null : releaseId
                };

                // Link to WorkOrder
                if (woLookup.TryGetValue(woNumber, out var wo))
                    flowEvent.WorkOrderId = wo.Id;

                // Link to Release (for Ship events)
                if (!string.IsNullOrEmpty(releaseId) && releaseLookup.TryGetValue(releaseId, out var release))
                    flowEvent.ReleaseId = release.Id;

                _db.WOFlowEvents.Add(flowEvent);
                count++;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {count} WOFlow events.");
        }

        private async Task ImportInventory(
            XLWorkbook workbook,
            Dictionary<string, Tool> toolLookup)
        {
            if (!workbook.TryGetWorksheet("Inventory", out var ws))
            {
                _log.Add("WARNING: No 'Inventory' sheet found.");
                return;
            }

            int count = 0;
            foreach (var row in ws.RowsUsed().Skip(1))
            {
                var woNumber = row.Cell(1).GetString().Trim();
                var toolCode = row.Cell(2).GetString().Trim();
                var qtyStr = row.Cell(3).GetString().Trim();
                var timestampVal = row.Cell(4).Value;
                var notes = row.Cell(5).GetString().Trim();

                if (string.IsNullOrEmpty(toolCode)) continue;

                int qty = 0;
                if (!int.TryParse(qtyStr, out qty) || qty == 0) continue;

                if (!toolLookup.TryGetValue(toolCode, out var tool)) continue;

                DateTime timestamp = ParseDate(timestampVal) ?? DateTime.UtcNow;

                var invLine = new InventoryLine
                {
                    ToolId = tool.Id,
                    SourceWorkOrderNumber = string.IsNullOrEmpty(woNumber) ? "INV" : woNumber,
                    Quantity = qty,
                    InvTimestamp = DateTime.SpecifyKind(timestamp, DateTimeKind.Utc),
                    Notes = notes
                };

                _db.InventoryLines.Add(invLine);
                count++;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Imported {count} inventory lines.");
        }

        public async Task<bool> ImportMasterTools(string filePath)
        {
            try
            {
                using var workbook = new XLWorkbook(filePath);
                var ws = workbook.Worksheets.First(); // "Quote" sheet

                // Load existing tools for matching by ToolCode
                var existingTools = await _db.Tools.ToListAsync();
                var toolLookup = existingTools.ToDictionary(
                    t => t.ToolCode.Trim().ToLowerInvariant(),
                    t => t);

                // Build sorted list for prefix matching (longest code first)
                var toolsByCodeDesc = existingTools
                    .OrderByDescending(t => t.ToolCode.Trim().Length)
                    .ToList();

                // Pre-load all existing price breaks for per-tool clearing
                var allExistingBreaks = await _db.ToolPriceBreaks.ToListAsync();
                var breaksByToolId = allExistingBreaks.GroupBy(pb => pb.ToolId)
                    .ToDictionary(g => g.Key, g => g.ToList());

                int updatedCount = 0;
                int createdCount = 0;
                int prefixMatchCount = 0;
                int priceCount = 0;
                var processedToolIds = new HashSet<int>();

                // Row 1 = Heat Treat Price, Row 2 = H13 Price, Row 3 = Headers, Data starts at Row 4
                var rows = ws.RowsUsed().Skip(3); // Skip config rows + header

                foreach (var row in rows)
                {
                    var partNumber = row.Cell(1).GetString().Trim();
                    if (string.IsNullOrEmpty(partNumber)) continue;

                    var revision = row.Cell(2).GetString().Trim();
                    var dieType = row.Cell(3).GetString().Trim();

                    // Parse finish dimensions (mm)
                    decimal? finishOdMm = ParseDecimal(row.Cell(4));
                    decimal? finishLengthMm = ParseDecimal(row.Cell(5));

                    // Parse steam grooves / features (col 6)
                    var steamRaw = row.Cell(6).GetString().Trim();
                    int? steamGrooveCount = null;
                    string? additionalFeatures = null;
                    ParseSteamGrooves(steamRaw, out steamGrooveCount, out additionalFeatures);

                    // Parse blades cost (col 18)
                    decimal? bladesCost = ParseDecimal(row.Cell(18));

                    // Quote info
                    var quoteNumber = row.Cell(19).GetString().Trim();
                    DateTime? quoteDate = ParseDate(row.Cell(20).Value);
                    var quotedBy = row.Cell(21).GetString().Trim();
                    var poReceivedStr = row.Cell(22).GetString().Trim();
                    bool poReceived = poReceivedStr.Equals("Yes", StringComparison.OrdinalIgnoreCase);

                    // Type (col 23)
                    var type = row.Cell(23).GetString().Trim();

                    // Try to find existing tool: exact match first, then prefix match
                    var key = partNumber.ToLowerInvariant();
                    Tool tool;

                    if (toolLookup.TryGetValue(key, out var existing))
                    {
                        // Exact match
                        tool = existing;
                        updatedCount++;
                    }
                    else
                    {
                        // Prefix match: find an existing tool whose code is a prefix of this part number
                        var prefixMatch = toolsByCodeDesc.FirstOrDefault(t =>
                            key.StartsWith(t.ToolCode.Trim().ToLowerInvariant()));

                        if (prefixMatch != null)
                        {
                            tool = prefixMatch;
                            updatedCount++;
                            prefixMatchCount++;
                        }
                        else
                        {
                            // No match — create new non-Kanban tool
                            tool = new Tool
                            {
                                ToolCode = partNumber,
                                IsActive = true,
                                IsKanban = false,
                                MinStockPolicy = "0",
                                MaxStock = 0
                            };
                            _db.Tools.Add(tool);
                            toolLookup[key] = tool;
                            createdCount++;
                        }
                    }

                    // Apply spec fields (never change ToolCode on existing tools)
                    tool.Revision = string.IsNullOrEmpty(revision) ? null : revision;
                    tool.DieType = string.IsNullOrEmpty(dieType) ? null : dieType;
                    tool.FinishOdMm = finishOdMm;
                    tool.FinishLengthMm = finishLengthMm;
                    tool.SteamGrooveCount = steamGrooveCount;
                    tool.AdditionalFeatures = additionalFeatures;
                    tool.BladesCost = bladesCost;
                    tool.QuoteNumber = string.IsNullOrEmpty(quoteNumber) ? null : quoteNumber;
                    tool.QuoteDate = quoteDate.HasValue ? DateTime.SpecifyKind(quoteDate.Value, DateTimeKind.Utc) : null;
                    tool.QuotedBy = string.IsNullOrEmpty(quotedBy) ? null : quotedBy;
                    tool.PoReceived = poReceived;
                    tool.Type = string.IsNullOrEmpty(type) ? null : type;
                    tool.MaterialType = "H13";

                    // Clear existing price breaks for THIS tool only (once per tool)
                    if (tool.Id > 0 && processedToolIds.Add(tool.Id))
                    {
                        if (breaksByToolId.TryGetValue(tool.Id, out var existingBreaks))
                        {
                            _db.ToolPriceBreaks.RemoveRange(existingBreaks);
                        }
                        // Also clear any in-memory price breaks from a previous row matching this same tool
                        tool.PriceBreaks.Clear();
                    }

                    // Import price breaks (cols 8, 9, 10)
                    decimal? price1 = ParseDecimal(row.Cell(8));
                    decimal? price2 = ParseDecimal(row.Cell(9));
                    decimal? price4 = ParseDecimal(row.Cell(10));

                    if (price1.HasValue && price1.Value > 0)
                    {
                        tool.PriceBreaks.Add(new ToolPriceBreak { Quantity = 1, Price = price1.Value });
                        priceCount++;
                    }
                    if (price2.HasValue && price2.Value > 0)
                    {
                        tool.PriceBreaks.Add(new ToolPriceBreak { Quantity = 2, Price = price2.Value });
                        priceCount++;
                    }
                    if (price4.HasValue && price4.Value > 0)
                    {
                        tool.PriceBreaks.Add(new ToolPriceBreak { Quantity = 4, Price = price4.Value });
                        priceCount++;
                    }
                }

                await _db.SaveChangesAsync();
                _log.Add($"Updated {updatedCount} existing tools ({prefixMatchCount} by prefix match), created {createdCount} new tools, with {priceCount} price breaks.");

                // Auto-link prints from the Prints folder
                var printsFolder = Path.Combine(Path.GetDirectoryName(filePath) ?? "", "Prints");
                if (Directory.Exists(printsFolder))
                {
                    await LinkPrints(printsFolder);
                }
                else
                {
                    _log.Add($"WARNING: Prints folder not found at {printsFolder}, skipping document linking.");
                }

                return true;
            }
            catch (Exception ex)
            {
                _log.Add($"MASTER TOOL IMPORT FAILED: {ex.Message}");
                _log.Add(ex.StackTrace ?? "");
                return false;
            }
        }

        private static decimal? ParseDecimal(IXLCell cell)
        {
            var val = cell.Value;
            if (val.IsNumber)
                return (decimal)val.GetNumber();
            if (val.IsText)
            {
                var text = val.GetText().Trim();
                if (text.Equals("Unknown", StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(text))
                    return null;
                if (decimal.TryParse(text, out decimal d))
                    return d;
            }
            return null;
        }

        private static void ParseSteamGrooves(string raw, out int? grooveCount, out string? features)
        {
            grooveCount = null;
            features = null;

            if (string.IsNullOrEmpty(raw) || raw == "0") return;

            // Check for groove counts (3 or 4), possibly with modifiers
            if (raw.StartsWith("3", StringComparison.Ordinal))
            {
                grooveCount = 3;
                var remainder = raw.Substring(1).Trim().TrimStart('*').Trim();
                if (!string.IsNullOrEmpty(remainder))
                    features = remainder;
            }
            else if (raw.StartsWith("4", StringComparison.Ordinal))
            {
                grooveCount = 4;
                var remainder = raw.Substring(1).Trim().TrimStart('*', ',').Trim();
                if (!string.IsNullOrEmpty(remainder))
                    features = remainder;
            }
            else if (raw.StartsWith("6", StringComparison.Ordinal))
            {
                grooveCount = 6;
            }
            else
            {
                // Non-numeric: HT, MILL, CVD, GRIND, TAP, etc.
                features = raw;
            }
        }

        // Helper: parse various date formats from Excel cells
        private static DateTime? ParseDate(XLCellValue value)
        {
            if (value.IsDateTime)
                return value.GetDateTime();
            if (value.IsText)
            {
                var text = value.GetText().Trim();
                if (DateTime.TryParse(text, out var dt))
                    return dt;
            }
            if (value.IsNumber)
            {
                try { return DateTime.FromOADate(value.GetNumber()); }
                catch { return null; }
            }
            return null;
        }

        private async Task LinkPrints(string printsFolder)
        {
            var pdfFiles = Directory.GetFiles(printsFolder, "*.pdf");
            if (pdfFiles.Length == 0)
            {
                _log.Add("No PDF files found in Prints folder.");
                return;
            }

            // Resolve the documents base path for copying files
            var basePath = _documentsBasePath ?? "ToolDocuments";

            // Build a lookup of tool codes to Tool IDs and ToolCodes
            var tools = await _db.Tools
                .Select(t => new { t.Id, t.ToolCode })
                .ToListAsync();
            var toolLookup = tools.ToDictionary(
                t => t.ToolCode.Trim().ToLowerInvariant(),
                t => t);

            // Sorted by code length descending for prefix matching (longest match wins)
            var toolsSorted = tools.OrderByDescending(t => t.ToolCode.Trim().Length).ToList();

            // Load existing documents to avoid duplicates
            var existingDocs = await _db.ToolDocuments
                .Select(d => new { d.ToolId, d.FileName })
                .ToListAsync();
            var existingDocSet = new HashSet<string>(
                existingDocs.Select(d => $"{d.ToolId}|{d.FileName}"),
                StringComparer.OrdinalIgnoreCase);

            int linked = 0;
            int notMatched = 0;

            foreach (var pdfPath in pdfFiles)
            {
                var fileNameNoExt = Path.GetFileNameWithoutExtension(pdfPath).ToLowerInvariant();
                var actualFileName = Path.GetFileName(pdfPath);

                // Try exact match first, then prefix match
                var matchedTool = toolLookup.TryGetValue(fileNameNoExt, out var exactMatch)
                    ? exactMatch
                    : toolsSorted.FirstOrDefault(t =>
                        fileNameNoExt.StartsWith(t.ToolCode.Trim().ToLowerInvariant()));

                if (matchedTool == null)
                {
                    notMatched++;
                    continue;
                }

                // Skip if already linked
                var docKey = $"{matchedTool.Id}|{actualFileName}";
                if (existingDocSet.Contains(docKey))
                    continue;

                // Copy the file into ToolDocuments/{ToolCode}/
                var destFolder = Path.Combine(basePath, matchedTool.ToolCode);
                Directory.CreateDirectory(destFolder);
                var destPath = Path.Combine(destFolder, actualFileName);

                // Only copy if source and dest are different
                if (!string.Equals(Path.GetFullPath(pdfPath), Path.GetFullPath(destPath), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(pdfPath, destPath, overwrite: true);
                }

                // Store relative path: {ToolCode}/{FileName}
                var doc = new ToolDocument
                {
                    ToolId = matchedTool.Id,
                    FileName = actualFileName,
                    FilePath = Path.Combine(matchedTool.ToolCode, actualFileName),
                    DocumentType = "Blueprint",
                    Description = "Auto-linked from Prints folder",
                    UploadDate = DateTime.UtcNow
                };
                _db.ToolDocuments.Add(doc);
                existingDocSet.Add(docKey);
                linked++;
            }

            await _db.SaveChangesAsync();
            _log.Add($"Linked {linked} blueprint PDFs to tools ({notMatched} PDFs did not match any tool code).");
        }

        public async Task<bool> UpdateKanbanFromExcel(string filePath)
        {
            try
            {
                using var workbook = new XLWorkbook(filePath);
                var ws = workbook.Worksheets.First();

                // Load all existing tools
                var existingTools = await _db.Tools.ToListAsync();
                var toolLookup = existingTools.ToDictionary(
                    t => t.ToolCode.Trim().ToLowerInvariant(),
                    t => t);

                // Track which tool IDs appear in the kanban list
                var kanbanToolIds = new HashSet<int>();

                int updatedCount = 0;
                int createdCount = 0;

                foreach (var row in ws.RowsUsed().Skip(1)) // Skip header
                {
                    var toolCode = row.Cell(1).GetString().Trim();
                    if (string.IsNullOrEmpty(toolCode)) continue;

                    var description = row.Cell(2).GetString().Trim();
                    var kanbanClass = row.Cell(3).GetString().Trim();
                    var jobNumber = row.Cell(4).GetString().Trim();
                    var qbJob = row.Cell(5).GetString().Trim();
                    var minPolicy = row.Cell(6).GetString().Trim();
                    var maxStr = row.Cell(7).GetString().Trim();

                    int maxStock = 0;
                    int.TryParse(maxStr, out maxStock);

                    // Use JobNumber from column 4, fallback to QB Job
                    if (string.IsNullOrEmpty(jobNumber))
                        jobNumber = qbJob;

                    var key = toolCode.ToLowerInvariant();
                    Tool tool;

                    if (toolLookup.TryGetValue(key, out var existing))
                    {
                        tool = existing;
                        updatedCount++;
                    }
                    else
                    {
                        // Create new kanban tool
                        tool = new Tool
                        {
                            ToolCode = toolCode,
                            IsActive = true,
                            MaterialType = "H13"
                        };
                        _db.Tools.Add(tool);
                        toolLookup[key] = tool;
                        createdCount++;
                    }

                    // Update kanban fields
                    tool.IsKanban = true;
                    tool.Description = description;
                    tool.KanbanCardClass = string.IsNullOrEmpty(kanbanClass) ? null : kanbanClass;
                    tool.JobNumber = string.IsNullOrEmpty(jobNumber) ? null : jobNumber;
                    tool.QbJobNumber = string.IsNullOrEmpty(qbJob) ? null : qbJob;
                    tool.MinStockPolicy = string.IsNullOrEmpty(minPolicy) ? "0" : minPolicy;
                    tool.MaxStock = maxStock;

                    kanbanToolIds.Add(tool.Id);
                }

                // Un-flag tools that were previously kanban but are no longer in the list
                int removedCount = 0;
                foreach (var t in existingTools.Where(t => t.IsKanban && t.Id > 0 && !kanbanToolIds.Contains(t.Id)))
                {
                    t.IsKanban = false;
                    removedCount++;
                    _log.Add($"Tool '{t.ToolCode}' removed from kanban list.");
                }

                await _db.SaveChangesAsync();
                _log.Add($"Kanban update: {updatedCount} updated, {createdCount} created, {removedCount} removed from kanban.");

                return true;
            }
            catch (Exception ex)
            {
                _log.Add($"KANBAN UPDATE FAILED: {ex.Message}");
                _log.Add(ex.StackTrace ?? "");
                return false;
            }
        }

        // Helper: map Excel WO status to domain status
        private static string MapWoStatus(string excelStatus)
        {
            if (string.IsNullOrEmpty(excelStatus)) return "ACTIVE";

            return excelStatus.Trim().ToLower() switch
            {
                "in process" => "ACTIVE",
                "open" => "ACTIVE",
                "closed" => "COMPLETED",
                "completed" => "COMPLETED",
                "cancelled" => "CANCELLED",
                "canceled" => "CANCELLED",
                _ => "ACTIVE"
            };
        }
    }
}
