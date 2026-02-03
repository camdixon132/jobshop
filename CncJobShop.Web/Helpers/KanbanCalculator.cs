using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using CncJobShop.Web.Models;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Helpers
{
    /// <summary>
    /// Computes NotMapped calculated properties on domain entities
    /// by querying WOFlowEvents, Allocations, and MilkRunItems.
    /// Uses batched queries to avoid N+1 problems.
    /// </summary>
    public static class KanbanCalculator
    {
        /// <summary>
        /// Hydrate QuantityShipped, QuantityAllocated, and QuantityStaged
        /// on a collection of ReleaseLineItems.
        /// QuantityRemaining and QuantityShort are derived getters on the entity.
        /// </summary>
        public static async Task HydrateReleaseLineItems(
            ApplicationDbContext db,
            IEnumerable<ReleaseLineItem> lineItems)
        {
            var lineItemList = lineItems.ToList();
            if (lineItemList.Count == 0) return;

            var lineItemIds = lineItemList.Select(li => li.Id).ToHashSet();
            var releaseIds = lineItemList.Select(li => li.ReleaseId).Distinct().ToList();
            var toolIds = lineItemList.Select(li => li.ToolId).Distinct().ToList();

            // Shipped: from WOFlowEvents where EventType="Ship" grouped by (ReleaseId, ToolId)
            var shipped = await db.WOFlowEvents
                .Where(e => e.EventType == "Ship" && e.ReleaseId != null && releaseIds.Contains(e.ReleaseId.Value))
                .GroupBy(e => new { e.ReleaseId, e.ToolId })
                .Select(g => new { g.Key.ReleaseId, g.Key.ToolId, Total = g.Sum(e => e.Quantity) })
                .ToDictionaryAsync(x => (x.ReleaseId!.Value, x.ToolId), x => x.Total);

            // Allocated: from Allocations grouped by ReleaseLineItemId
            var allocated = await db.Allocations
                .Where(a => lineItemIds.Contains(a.ReleaseLineItemId))
                .GroupBy(a => a.ReleaseLineItemId)
                .Select(g => new { ReleaseLineItemId = g.Key, Total = g.Sum(a => a.Quantity) })
                .ToDictionaryAsync(x => x.ReleaseLineItemId, x => x.Total);

            // Staged: from MilkRunItems where Status="QUEUED" grouped by ReleaseLineItemId
            var staged = await db.MilkRunItems
                .Where(m => m.Status == "QUEUED" && m.ReleaseLineItemId.HasValue && lineItemIds.Contains(m.ReleaseLineItemId.Value))
                .GroupBy(m => m.ReleaseLineItemId!.Value)
                .Select(g => new { ReleaseLineItemId = g.Key, Total = g.Sum(m => m.Quantity) })
                .ToDictionaryAsync(x => x.ReleaseLineItemId, x => x.Total);

            foreach (var li in lineItemList)
            {
                li.QuantityShipped = shipped.GetValueOrDefault((li.ReleaseId, li.ToolId));
                li.QuantityAllocated = allocated.GetValueOrDefault(li.Id);
                li.QuantityStaged = staged.GetValueOrDefault(li.Id);
            }
        }

        /// <summary>
        /// Hydrate QuantityShipped, QuantityToInventory, QuantityRemaining,
        /// QuantityAllocated, and QuantityAvailable on a collection of WorkOrders.
        /// </summary>
        public static async Task HydrateWorkOrders(
            ApplicationDbContext db,
            IEnumerable<WorkOrder> workOrders)
        {
            var woList = workOrders.ToList();
            if (woList.Count == 0) return;

            var woIds = woList.Select(wo => wo.Id).ToHashSet();

            // WOFlowEvents grouped by (WorkOrderId, EventType)
            var flowEvents = await db.WOFlowEvents
                .Where(e => e.WorkOrderId != null && woIds.Contains(e.WorkOrderId.Value))
                .GroupBy(e => new { e.WorkOrderId, e.EventType })
                .Select(g => new { g.Key.WorkOrderId, g.Key.EventType, Total = g.Sum(e => e.Quantity) })
                .ToListAsync();

            var flowDict = flowEvents.ToDictionary(
                x => (x.WorkOrderId!.Value, x.EventType),
                x => x.Total);

            // Allocations grouped by WorkOrderId
            var allocated = await db.Allocations
                .Where(a => a.WorkOrderId != null && woIds.Contains(a.WorkOrderId.Value))
                .GroupBy(a => a.WorkOrderId!.Value)
                .Select(g => new { WorkOrderId = g.Key, Total = g.Sum(a => a.Quantity) })
                .ToDictionaryAsync(x => x.WorkOrderId, x => x.Total);

            // Milk run queued quantities grouped by WorkOrderId
            var milkRunQueued = await db.MilkRunItems
                .Where(m => m.Status == "QUEUED" && m.WorkOrderId != null && woIds.Contains(m.WorkOrderId.Value))
                .GroupBy(m => m.WorkOrderId!.Value)
                .Select(g => new { WorkOrderId = g.Key, Total = g.Sum(m => m.Quantity) })
                .ToDictionaryAsync(x => x.WorkOrderId, x => x.Total);

            foreach (var wo in woList)
            {
                wo.QuantityShipped = flowDict.GetValueOrDefault((wo.Id, "Ship"));
                wo.QuantityToInventory = flowDict.GetValueOrDefault((wo.Id, "Inventory"));
                wo.QuantityOnMilkRun = milkRunQueued.GetValueOrDefault(wo.Id);
                wo.QuantityRemaining = wo.QuantityPlanned - wo.QuantityShipped - wo.QuantityToInventory - wo.QuantityOnMilkRun;
                wo.QuantityAllocated = allocated.GetValueOrDefault(wo.Id);
                wo.QuantityAvailable = wo.QuantityRemaining - wo.QuantityAllocated;
            }
        }

        /// <summary>
        /// Hydrate QuantityAllocated and QuantityAvailable on a collection of InventoryLines.
        /// </summary>
        public static async Task HydrateInventoryLines(
            ApplicationDbContext db,
            IEnumerable<InventoryLine> inventoryLines)
        {
            var invList = inventoryLines.ToList();
            if (invList.Count == 0) return;

            var invIds = invList.Select(il => il.Id).ToHashSet();

            var allocated = await db.Allocations
                .Where(a => a.InventoryLineId != null && invIds.Contains(a.InventoryLineId.Value))
                .GroupBy(a => a.InventoryLineId!.Value)
                .Select(g => new { InventoryLineId = g.Key, Total = g.Sum(a => a.Quantity) })
                .ToDictionaryAsync(x => x.InventoryLineId, x => x.Total);

            foreach (var il in invList)
            {
                il.QuantityAllocated = allocated.GetValueOrDefault(il.Id);
                il.QuantityAvailable = il.Quantity - il.QuantityAllocated;
            }
        }

        /// <summary>
        /// Get available inventory per tool (On Hand minus Allocated).
        /// Returns Dictionary of ToolId -> available quantity.
        /// </summary>
        public static async Task<Dictionary<int, int>> GetToolAvailableInventory(
            ApplicationDbContext db)
        {
            // Total on hand per tool
            var onHand = await db.InventoryLines
                .GroupBy(il => il.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(il => il.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Total allocated from inventory per tool
            var allocatedFromInv = await db.Allocations
                .Where(a => a.SourceType == "INVENTORY")
                .GroupBy(a => a.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(a => a.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            var result = new Dictionary<int, int>();
            foreach (var kvp in onHand)
            {
                var alloc = allocatedFromInv.GetValueOrDefault(kvp.Key);
                result[kvp.Key] = kvp.Value - alloc;
            }

            return result;
        }

        /// <summary>
        /// Compute per-tool summary data for the Kanban Master grid.
        /// Returns a dictionary keyed by ToolId.
        /// </summary>
        public static async Task<Dictionary<int, ToolSummary>> HydrateToolSummaries(
            ApplicationDbContext db)
        {
            // InProcess: QuantityRemaining on ACTIVE work orders per tool
            // QuantityRemaining = QuantityPlanned - Ship events - Inventory events
            var woPlanned = await db.WorkOrders
                .Where(wo => wo.Status == "ACTIVE")
                .GroupBy(wo => wo.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(wo => wo.QuantityPlanned) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            var woConsumed = await db.WOFlowEvents
                .Where(e => e.WorkOrderId != null && e.WorkOrder!.Status == "ACTIVE")
                .GroupBy(e => e.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(e => e.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Inventory: sum of InventoryLine.Quantity per tool
            var inventory = await db.InventoryLines
                .GroupBy(il => il.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(il => il.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // MilkRun: sum of MilkRunItem.Quantity where Status = "QUEUED" per tool
            var milkRun = await db.MilkRunItems
                .Where(m => m.Status == "QUEUED")
                .GroupBy(m => m.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(m => m.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Released: sum of (QuantityOrdered - shipped) across OPEN/PARTIAL releases per tool
            var releasedOrdered = await db.ReleaseLineItems
                .Where(rli => rli.Release.Status == "OPEN" || rli.Release.Status == "PARTIAL")
                .GroupBy(rli => rli.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(rli => rli.QuantityOrdered) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Shipped against those open/partial releases
            var openReleaseIds = await db.Releases
                .Where(r => r.Status == "OPEN" || r.Status == "PARTIAL")
                .Select(r => r.Id)
                .ToListAsync();

            var releasedShipped = await db.WOFlowEvents
                .Where(e => e.EventType == "Ship" && e.ReleaseId != null && openReleaseIds.Contains(e.ReleaseId.Value))
                .GroupBy(e => e.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(e => e.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Shipped: total Ship events per tool (all time)
            var shipped = await db.WOFlowEvents
                .Where(e => e.EventType == "Ship")
                .GroupBy(e => e.ToolId)
                .Select(g => new { ToolId = g.Key, Total = g.Sum(e => e.Quantity) })
                .ToDictionaryAsync(x => x.ToolId, x => x.Total);

            // Collect all tool IDs
            var allToolIds = new HashSet<int>();
            foreach (var d in new[] { woPlanned, inventory, milkRun, releasedOrdered, shipped })
                foreach (var k in d.Keys)
                    allToolIds.Add(k);

            var result = new Dictionary<int, ToolSummary>();
            foreach (var toolId in allToolIds)
            {
                var planned = woPlanned.GetValueOrDefault(toolId);
                var consumed = woConsumed.GetValueOrDefault(toolId);
                var relOrdered = releasedOrdered.GetValueOrDefault(toolId);
                var relShipped = releasedShipped.GetValueOrDefault(toolId);

                result[toolId] = new ToolSummary
                {
                    InProcess = planned - consumed,
                    Inventory = inventory.GetValueOrDefault(toolId),
                    MilkRun = milkRun.GetValueOrDefault(toolId),
                    Released = relOrdered - relShipped,
                    Shipped = shipped.GetValueOrDefault(toolId)
                };
            }

            return result;
        }
    }
}
