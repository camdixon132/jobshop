using CncJobShop.Domain.Entities;

namespace CncJobShop.Infrastructure.Data
{
    public static class DbSeeder
    {
        public static void SeedData(ApplicationDbContext context)
        {
            // Seed material types if not present
            SeedMaterialTypes(context);

            // Only seed if database is empty
            if (context.Tools.Any())
                return;

            Console.WriteLine("Seeding database with sample data...");

            // ── 1. Tools ───────────────────────────────────────────────────
            var tools = new List<Tool>
            {
                new Tool
                {
                    ToolCode = "P26160WD",
                    Description = "Hydraulic Pump Housing",
                    MinStockPolicy = "5",
                    MaxStock = 10,
                    KanbanCardClass = "A",
                    IsActive = true
                },
                new Tool
                {
                    ToolCode = "P15280AB",
                    Description = "Drive Shaft Assembly",
                    MinStockPolicy = "ORDER",
                    MaxStock = 3,
                    KanbanCardClass = "B",
                    IsActive = true
                },
                new Tool
                {
                    ToolCode = "P33450XY",
                    Description = "Valve Body",
                    MinStockPolicy = "3",
                    MaxStock = 8,
                    KanbanCardClass = "A",
                    IsActive = true
                },
                new Tool
                {
                    ToolCode = "P44720MN",
                    Description = "Transmission Case",
                    MinStockPolicy = "ORDER",
                    MaxStock = 2,
                    KanbanCardClass = "C",
                    IsActive = true
                },
                new Tool
                {
                    ToolCode = "P58910PQ",
                    Description = "Gear Set",
                    MinStockPolicy = "10",
                    MaxStock = 20,
                    KanbanCardClass = "A",
                    IsActive = true
                }
            };

            context.Tools.AddRange(tools);
            context.SaveChanges();

            // Quick lookup by code
            var pumpHousing   = tools.First(t => t.ToolCode == "P26160WD");
            var driveShaft    = tools.First(t => t.ToolCode == "P15280AB");
            var valveBody     = tools.First(t => t.ToolCode == "P33450XY");
            var transCase     = tools.First(t => t.ToolCode == "P44720MN");
            var gearSet       = tools.First(t => t.ToolCode == "P58910PQ");

            // ── 2. Purchase Order ──────────────────────────────────────────
            var po = new PurchaseOrder
            {
                PoNumber = "GKN-2024-001",
                CustomerName = "GKN Automotive",
                ValidFrom = new DateTime(2024, 1, 15, 0, 0, 0, DateTimeKind.Utc),
                ValidUntil = new DateTime(2025, 12, 31, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Blanket PO for hydraulic components - 2 year term",
                CreatedDate = new DateTime(2024, 1, 15, 0, 0, 0, DateTimeKind.Utc)
            };

            context.PurchaseOrders.Add(po);
            context.SaveChanges();

            // ── 3. Releases ────────────────────────────────────────────────
            // Release 1: Older, partially fulfilled (overdue)
            var release1 = new Release
            {
                PurchaseOrderId = po.Id,
                ReleaseNumber = "R-2024-0015",
                ReleaseDate = new DateTime(2024, 10, 1, 0, 0, 0, DateTimeKind.Utc),
                DueDate = new DateTime(2024, 11, 26, 0, 0, 0, DateTimeKind.Utc),
                Status = "PARTIAL",
                Notes = "Partially shipped - pump housings and valve bodies",
                CreatedDate = new DateTime(2024, 10, 1, 0, 0, 0, DateTimeKind.Utc)
            };

            // Release 2: Current, being worked
            var release2 = new Release
            {
                PurchaseOrderId = po.Id,
                ReleaseNumber = "R-2024-0022",
                ReleaseDate = new DateTime(2024, 11, 15, 0, 0, 0, DateTimeKind.Utc),
                DueDate = new DateTime(2025, 1, 10, 0, 0, 0, DateTimeKind.Utc),
                Status = "OPEN",
                Notes = "Mixed order - pump housings, drive shafts, gear sets",
                CreatedDate = new DateTime(2024, 11, 15, 0, 0, 0, DateTimeKind.Utc)
            };

            // Release 3: Just arrived, brand new
            var release3 = new Release
            {
                PurchaseOrderId = po.Id,
                ReleaseNumber = "R-2024-0031",
                ReleaseDate = new DateTime(2024, 12, 1, 0, 0, 0, DateTimeKind.Utc),
                DueDate = new DateTime(2025, 1, 26, 0, 0, 0, DateTimeKind.Utc),
                Status = "OPEN",
                Notes = "New release - trans cases and valve bodies needed",
                CreatedDate = new DateTime(2024, 12, 1, 0, 0, 0, DateTimeKind.Utc)
            };

            context.Releases.AddRange(release1, release2, release3);
            context.SaveChanges();

            // ── 4. Release Line Items ──────────────────────────────────────
            // Release 1 lines (6 pump housings, 8 valve bodies)
            var r1_pumpHousing = new ReleaseLineItem
            {
                ReleaseId = release1.Id,
                ToolId = pumpHousing.Id,
                QuantityOrdered = 6,
                CreatedDate = new DateTime(2024, 10, 1, 0, 0, 0, DateTimeKind.Utc)
            };
            var r1_valveBody = new ReleaseLineItem
            {
                ReleaseId = release1.Id,
                ToolId = valveBody.Id,
                QuantityOrdered = 8,
                CreatedDate = new DateTime(2024, 10, 1, 0, 0, 0, DateTimeKind.Utc)
            };

            // Release 2 lines (4 pump housings, 2 drive shafts, 12 gear sets)
            var r2_pumpHousing = new ReleaseLineItem
            {
                ReleaseId = release2.Id,
                ToolId = pumpHousing.Id,
                QuantityOrdered = 4,
                CreatedDate = new DateTime(2024, 11, 15, 0, 0, 0, DateTimeKind.Utc)
            };
            var r2_driveShaft = new ReleaseLineItem
            {
                ReleaseId = release2.Id,
                ToolId = driveShaft.Id,
                QuantityOrdered = 2,
                CreatedDate = new DateTime(2024, 11, 15, 0, 0, 0, DateTimeKind.Utc)
            };
            var r2_gearSet = new ReleaseLineItem
            {
                ReleaseId = release2.Id,
                ToolId = gearSet.Id,
                QuantityOrdered = 12,
                CreatedDate = new DateTime(2024, 11, 15, 0, 0, 0, DateTimeKind.Utc)
            };

            // Release 3 lines (2 trans cases, 5 valve bodies)
            var r3_transCase = new ReleaseLineItem
            {
                ReleaseId = release3.Id,
                ToolId = transCase.Id,
                QuantityOrdered = 2,
                CreatedDate = new DateTime(2024, 12, 1, 0, 0, 0, DateTimeKind.Utc)
            };
            var r3_valveBody = new ReleaseLineItem
            {
                ReleaseId = release3.Id,
                ToolId = valveBody.Id,
                QuantityOrdered = 5,
                CreatedDate = new DateTime(2024, 12, 1, 0, 0, 0, DateTimeKind.Utc)
            };

            context.ReleaseLineItems.AddRange(
                r1_pumpHousing, r1_valveBody,
                r2_pumpHousing, r2_driveShaft, r2_gearSet,
                r3_transCase, r3_valveBody);
            context.SaveChanges();

            // ── 5. Work Orders ─────────────────────────────────────────────
            // W213-1: Pump Housing batch (10 planned, some shipped/inventoried)
            var wo213_1 = new WorkOrder
            {
                WorkOrderNumber = "W213-1",
                ToolId = pumpHousing.Id,
                QuantityPlanned = 10,
                CreatedDate = new DateTime(2024, 9, 15, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Pump housing batch for GKN demand"
            };

            // W213-2: Drive Shaft batch (3 planned, just started)
            var wo213_2 = new WorkOrder
            {
                WorkOrderNumber = "W213-2",
                ToolId = driveShaft.Id,
                QuantityPlanned = 3,
                CreatedDate = new DateTime(2024, 11, 20, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Drive shafts for R-2024-0022"
            };

            // W214-1: Valve Body batch (10 planned, some shipped/inventoried)
            var wo214_1 = new WorkOrder
            {
                WorkOrderNumber = "W214-1",
                ToolId = valveBody.Id,
                QuantityPlanned = 10,
                CreatedDate = new DateTime(2024, 9, 20, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Valve body batch for GKN"
            };

            // W214-2: Gear Set batch (15 planned, some moved to inventory)
            var wo214_2 = new WorkOrder
            {
                WorkOrderNumber = "W214-2",
                ToolId = gearSet.Id,
                QuantityPlanned = 15,
                CreatedDate = new DateTime(2024, 11, 1, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Gear set batch for stock replenishment"
            };

            // W215-1: Transmission Case (2 planned, just started for R-0031)
            var wo215_1 = new WorkOrder
            {
                WorkOrderNumber = "W215-1",
                ToolId = transCase.Id,
                QuantityPlanned = 2,
                CreatedDate = new DateTime(2024, 12, 5, 0, 0, 0, DateTimeKind.Utc),
                Status = "ACTIVE",
                Notes = "Trans cases for R-2024-0031"
            };

            context.WorkOrders.AddRange(wo213_1, wo213_2, wo214_1, wo214_2, wo215_1);
            context.SaveChanges();

            // ── 6. Inventory Lines (finished parts on the shelf) ───────────
            // Old pump housing stock (predates current WOs)
            var inv_pumpOld = new InventoryLine
            {
                ToolId = pumpHousing.Id,
                SourceWorkOrderNumber = "INV",
                Quantity = 3,
                InvTimestamp = new DateTime(2024, 8, 1, 0, 0, 0, DateTimeKind.Utc),
                Notes = "Carried over stock from prior period",
                CreatedDate = new DateTime(2024, 8, 1, 0, 0, 0, DateTimeKind.Utc)
            };

            // Pump housings moved from W213-1 to inventory
            var inv_pumpW213 = new InventoryLine
            {
                ToolId = pumpHousing.Id,
                SourceWorkOrderNumber = "W213-1",
                Quantity = 5,
                InvTimestamp = new DateTime(2024, 10, 15, 0, 0, 0, DateTimeKind.Utc),
                Notes = "From W213-1 completion",
                CreatedDate = new DateTime(2024, 10, 15, 0, 0, 0, DateTimeKind.Utc)
            };

            // Valve bodies moved from W214-1 to inventory
            var inv_valveW214 = new InventoryLine
            {
                ToolId = valveBody.Id,
                SourceWorkOrderNumber = "W214-1",
                Quantity = 2,
                InvTimestamp = new DateTime(2024, 10, 20, 0, 0, 0, DateTimeKind.Utc),
                Notes = "From W214-1 partial completion",
                CreatedDate = new DateTime(2024, 10, 20, 0, 0, 0, DateTimeKind.Utc)
            };

            // Gear sets moved from W214-2 to inventory
            var inv_gearW214 = new InventoryLine
            {
                ToolId = gearSet.Id,
                SourceWorkOrderNumber = "W214-2",
                Quantity = 8,
                InvTimestamp = new DateTime(2024, 11, 20, 0, 0, 0, DateTimeKind.Utc),
                Notes = "From W214-2 partial completion",
                CreatedDate = new DateTime(2024, 11, 20, 0, 0, 0, DateTimeKind.Utc)
            };

            context.InventoryLines.AddRange(inv_pumpOld, inv_pumpW213, inv_valveW214, inv_gearW214);
            context.SaveChanges();

            // ── 7. WOFlow Events (audit trail) ─────────────────────────────
            var flowEvents = new List<WOFlowEvent>
            {
                // W213-1: 5 pump housings moved to inventory
                new WOFlowEvent
                {
                    EventType = "Inventory",
                    WorkOrderNumber = "W213-1",
                    WorkOrderId = wo213_1.Id,
                    ToolId = pumpHousing.Id,
                    Quantity = 5,
                    Timestamp = new DateTime(2024, 10, 15, 0, 0, 0, DateTimeKind.Utc),
                    UserId = "cameron",
                    Notes = "Batch complete, moved to shelf"
                },

                // W213-1: 2 pump housings shipped to R-2024-0015 via milk run
                new WOFlowEvent
                {
                    EventType = "Ship",
                    WorkOrderNumber = "W213-1",
                    WorkOrderId = wo213_1.Id,
                    ToolId = pumpHousing.Id,
                    ReleaseId = release1.Id,
                    ReleaseNumber = "R-2024-0015",
                    Quantity = 2,
                    Method = "MILK_RUN",
                    Timestamp = new DateTime(2024, 10, 22, 0, 0, 0, DateTimeKind.Utc),
                    UserId = "cameron",
                    Notes = "Partial shipment on milk run"
                },

                // W214-1: 2 valve bodies moved to inventory
                new WOFlowEvent
                {
                    EventType = "Inventory",
                    WorkOrderNumber = "W214-1",
                    WorkOrderId = wo214_1.Id,
                    ToolId = valveBody.Id,
                    Quantity = 2,
                    Timestamp = new DateTime(2024, 10, 20, 0, 0, 0, DateTimeKind.Utc),
                    UserId = "cameron",
                    Notes = "First batch off the line"
                },

                // W214-1: 4 valve bodies shipped to R-2024-0015 via milk run
                new WOFlowEvent
                {
                    EventType = "Ship",
                    WorkOrderNumber = "W214-1",
                    WorkOrderId = wo214_1.Id,
                    ToolId = valveBody.Id,
                    ReleaseId = release1.Id,
                    ReleaseNumber = "R-2024-0015",
                    Quantity = 4,
                    Method = "MILK_RUN",
                    Timestamp = new DateTime(2024, 10, 28, 0, 0, 0, DateTimeKind.Utc),
                    UserId = "cameron",
                    Notes = "Shipped with pump housings on same truck"
                },

                // W214-2: 8 gear sets moved to inventory
                new WOFlowEvent
                {
                    EventType = "Inventory",
                    WorkOrderNumber = "W214-2",
                    WorkOrderId = wo214_2.Id,
                    ToolId = gearSet.Id,
                    Quantity = 8,
                    Timestamp = new DateTime(2024, 11, 20, 0, 0, 0, DateTimeKind.Utc),
                    UserId = "cameron",
                    Notes = "First run complete"
                }
            };

            context.WOFlowEvents.AddRange(flowEvents);
            context.SaveChanges();

            // ── 8. Allocations (supply reserved for demand) ────────────────
            var allocations = new List<Allocation>
            {
                // R-2024-0015 / Pump Housing (6 ordered, 2 shipped, 4 remaining)
                // → 3 from old inventory + 1 from W213-1 inventory = 4 fully allocated
                new Allocation
                {
                    ReleaseLineItemId = r1_pumpHousing.Id,
                    ToolId = pumpHousing.Id,
                    WorkOrderNumber = "INV",
                    SourceType = "INVENTORY",
                    InventoryLineId = inv_pumpOld.Id,
                    Quantity = 3,
                    AllocatedDate = new DateTime(2024, 10, 2, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "FIFO - oldest inventory first"
                },
                new Allocation
                {
                    ReleaseLineItemId = r1_pumpHousing.Id,
                    ToolId = pumpHousing.Id,
                    WorkOrderNumber = "INV",
                    SourceType = "INVENTORY",
                    InventoryLineId = inv_pumpW213.Id,
                    Quantity = 1,
                    AllocatedDate = new DateTime(2024, 10, 16, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "Additional from W213-1 inventory"
                },

                // R-2024-0015 / Valve Body (8 ordered, 4 shipped, 4 remaining)
                // → 2 from inventory + 2 from W214-1 WIP = 4 fully allocated
                new Allocation
                {
                    ReleaseLineItemId = r1_valveBody.Id,
                    ToolId = valveBody.Id,
                    WorkOrderNumber = "INV",
                    SourceType = "INVENTORY",
                    InventoryLineId = inv_valveW214.Id,
                    Quantity = 2,
                    AllocatedDate = new DateTime(2024, 10, 21, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "From shelf stock"
                },
                new Allocation
                {
                    ReleaseLineItemId = r1_valveBody.Id,
                    ToolId = valveBody.Id,
                    WorkOrderNumber = "W214-1",
                    SourceType = "WIP",
                    WorkOrderId = wo214_1.Id,
                    Quantity = 2,
                    AllocatedDate = new DateTime(2024, 10, 21, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "From WIP - still on the floor"
                },

                // R-2024-0022 / Drive Shaft (2 ordered)
                // → 2 from W213-2 WIP = fully allocated
                new Allocation
                {
                    ReleaseLineItemId = r2_driveShaft.Id,
                    ToolId = driveShaft.Id,
                    WorkOrderNumber = "W213-2",
                    SourceType = "WIP",
                    WorkOrderId = wo213_2.Id,
                    Quantity = 2,
                    AllocatedDate = new DateTime(2024, 11, 21, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "ORDER policy - build triggered by release"
                },

                // R-2024-0022 / Gear Set (12 ordered)
                // → 8 from inventory = partially allocated (4 short)
                new Allocation
                {
                    ReleaseLineItemId = r2_gearSet.Id,
                    ToolId = gearSet.Id,
                    WorkOrderNumber = "INV",
                    SourceType = "INVENTORY",
                    InventoryLineId = inv_gearW214.Id,
                    Quantity = 8,
                    AllocatedDate = new DateTime(2024, 11, 21, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "All available shelf stock allocated"
                },

                // R-2024-0031 / Transmission Case (2 ordered)
                // → 2 from W215-1 WIP = fully allocated
                new Allocation
                {
                    ReleaseLineItemId = r3_transCase.Id,
                    ToolId = transCase.Id,
                    WorkOrderNumber = "W215-1",
                    SourceType = "WIP",
                    WorkOrderId = wo215_1.Id,
                    Quantity = 2,
                    AllocatedDate = new DateTime(2024, 12, 6, 0, 0, 0, DateTimeKind.Utc),
                    Notes = "ORDER policy - WO created for this release"
                }
            };

            // NOTE: R-2024-0022 / Pump Housing (4 ordered) has NO allocation → 4 SHORT
            // NOTE: R-2024-0031 / Valve Body (5 ordered) has NO allocation → 5 SHORT

            context.Allocations.AddRange(allocations);
            context.SaveChanges();

            Console.WriteLine("Seeded database successfully:");
            Console.WriteLine($"  {tools.Count} Tools");
            Console.WriteLine($"  1 Purchase Order ({po.PoNumber})");
            Console.WriteLine($"  3 Releases (R-2024-0015 PARTIAL, R-2024-0022 OPEN, R-2024-0031 OPEN)");
            Console.WriteLine($"  7 Release Line Items");
            Console.WriteLine($"  5 Work Orders (W213-1, W213-2, W214-1, W214-2, W215-1)");
            Console.WriteLine($"  4 Inventory Lines");
            Console.WriteLine($"  {flowEvents.Count} WOFlow Events");
            Console.WriteLine($"  {allocations.Count} Allocations");
            Console.WriteLine("  ** 2 release lines intentionally left SHORT for testing **");
        }

        private static void SeedMaterialTypes(ApplicationDbContext context)
        {
            if (context.MaterialTypes.Any())
                return;

            var h13 = new MaterialType
            {
                Name = "H13",
                StockCostPerLb = 2.39m,
                HeatTreatCostPerLb = 0.80m
            };

            context.MaterialTypes.Add(h13);
            context.SaveChanges();
            Console.WriteLine("Seeded default material type: H13 ($2.39/lb stock, $0.80/lb heat treat)");
        }
    }
}
