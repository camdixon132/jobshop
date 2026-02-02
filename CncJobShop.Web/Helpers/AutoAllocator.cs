using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Helpers
{
    /// <summary>
    /// Automatically allocates WIP supply to release demand whenever
    /// new work orders or new releases are created.
    /// </summary>
    public static class AutoAllocator
    {
        /// <summary>
        /// After a new WorkOrder is created, find open/partial release line items
        /// for the same tool that still have unmet demand and allocate from this WO.
        /// FIFO by release date (oldest release gets filled first).
        /// </summary>
        public static async Task AllocateNewWorkOrder(ApplicationDbContext db, WorkOrder wo)
        {
            // How much is available on this WO to allocate?
            var existingAllocated = await db.Allocations
                .Where(a => a.WorkOrderId == wo.Id)
                .SumAsync(a => a.Quantity);
            var available = wo.QuantityPlanned - existingAllocated;
            if (available <= 0) return;

            // Find release line items for this tool that still need quantity,
            // ordered by release date (FIFO)
            var candidates = await db.ReleaseLineItems
                .Include(rli => rli.Release)
                .Where(rli => rli.ToolId == wo.ToolId
                    && (rli.Release.Status == "OPEN" || rli.Release.Status == "PARTIAL"))
                .OrderBy(rli => rli.Release.ReleaseDate)
                .ThenBy(rli => rli.Id)
                .ToListAsync();

            if (candidates.Count == 0) return;

            // Hydrate to get QuantityShort
            await KanbanCalculator.HydrateReleaseLineItems(db, candidates);

            foreach (var rli in candidates)
            {
                if (available <= 0) break;
                if (rli.QuantityShort <= 0) continue;

                var allocQty = Math.Min(available, rli.QuantityShort);
                db.Allocations.Add(new Allocation
                {
                    ReleaseLineItemId = rli.Id,
                    WorkOrderNumber = wo.WorkOrderNumber,
                    WorkOrderId = wo.Id,
                    ToolId = wo.ToolId,
                    Quantity = allocQty,
                    SourceType = "WIP",
                    AllocatedDate = DateTime.UtcNow,
                    Notes = "Auto-allocated"
                });
                available -= allocQty;
            }
        }

        /// <summary>
        /// After a new Release is saved, for each line item find active WOs
        /// with available (unallocated) quantity for the same tool and allocate.
        /// FIFO by WO created date (oldest WO supplies first).
        /// </summary>
        public static async Task AllocateNewRelease(ApplicationDbContext db, Release release)
        {
            // Reload line items with tool info if needed
            var lineItems = await db.ReleaseLineItems
                .Where(rli => rli.ReleaseId == release.Id)
                .ToListAsync();

            if (lineItems.Count == 0) return;

            foreach (var rli in lineItems)
            {
                var demand = rli.QuantityOrdered; // fresh release, nothing shipped/allocated yet

                // Find active WOs for this tool with available qty, FIFO by created date
                var wos = await db.WorkOrders
                    .Where(wo => wo.ToolId == rli.ToolId && wo.Status == "ACTIVE")
                    .OrderBy(wo => wo.CreatedDate)
                    .ThenBy(wo => wo.Id)
                    .ToListAsync();

                if (wos.Count == 0) continue;

                // Hydrate to get QuantityAvailable
                await KanbanCalculator.HydrateWorkOrders(db, wos);

                foreach (var wo in wos)
                {
                    if (demand <= 0) break;
                    if (wo.QuantityAvailable <= 0) continue;

                    var allocQty = Math.Min(demand, wo.QuantityAvailable);
                    db.Allocations.Add(new Allocation
                    {
                        ReleaseLineItemId = rli.Id,
                        WorkOrderNumber = wo.WorkOrderNumber,
                        WorkOrderId = wo.Id,
                        ToolId = rli.ToolId,
                        Quantity = allocQty,
                        SourceType = "WIP",
                        AllocatedDate = DateTime.UtcNow,
                        Notes = "Auto-allocated"
                    });
                    demand -= allocQty;

                    // Update the in-memory available so subsequent line items
                    // for the same tool don't double-allocate
                    wo.QuantityAvailable -= allocQty;
                    wo.QuantityAllocated += allocQty;
                }
            }
        }
    }
}
