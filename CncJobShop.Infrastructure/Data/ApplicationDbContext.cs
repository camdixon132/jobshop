using CncJobShop.Domain.Entities;
using Microsoft.EntityFrameworkCore;
using System.Collections.Generic;
using System.Reflection.Emit;

namespace CncJobShop.Infrastructure.Data
{
    public class ApplicationDbContext : DbContext
    {
        public ApplicationDbContext(DbContextOptions<ApplicationDbContext> options)
            : base(options)
        {
        }

        // DbSet properties
        public DbSet<Tool> Tools { get; set; } = null!;
        public DbSet<PurchaseOrder> PurchaseOrders { get; set; } = null!;
        public DbSet<PurchaseOrderTool> PurchaseOrderTools { get; set; } = null!;
        public DbSet<Release> Releases { get; set; } = null!;
        public DbSet<ReleaseLineItem> ReleaseLineItems { get; set; } = null!;
        public DbSet<WorkOrder> WorkOrders { get; set; } = null!;
        public DbSet<InventoryLine> InventoryLines { get; set; } = null!;
        public DbSet<Allocation> Allocations { get; set; } = null!;
        public DbSet<MilkRunItem> MilkRunItems { get; set; } = null!;
        public DbSet<WOFlowEvent> WOFlowEvents { get; set; } = null!;
        public DbSet<WorkOrderStageLog> WorkOrderStageLogs { get; set; } = null!;
        public DbSet<ToolPriceBreak> ToolPriceBreaks { get; set; } = null!;
        public DbSet<ToolDocument> ToolDocuments { get; set; } = null!;
        public DbSet<MaterialType> MaterialTypes { get; set; } = null!;
        public DbSet<Vendor> Vendors { get; set; } = null!;
        public DbSet<OutboundPurchaseOrder> OutboundPurchaseOrders { get; set; } = null!;
        public DbSet<OutboundPurchaseOrderLine> OutboundPurchaseOrderLines { get; set; } = null!;
        public DbSet<Quote> Quotes { get; set; } = null!;
        public DbSet<QuoteLineItem> QuoteLineItems { get; set; } = null!;
        public DbSet<QuoteLineItemPriceBreak> QuoteLineItemPriceBreaks { get; set; } = null!;
        public DbSet<PdfTemplate> PdfTemplates { get; set; } = null!;
        public DbSet<Customer> Customers { get; set; } = null!;
        public DbSet<StockStandard> StockStandards { get; set; } = null!;
        public DbSet<DieTypeMapping> DieTypeMappings { get; set; } = null!;
        public DbSet<User> Users { get; set; } = null!;

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            base.OnModelCreating(modelBuilder);

            // Configure Tool entity
            modelBuilder.Entity<Tool>(entity =>
            {
                entity.HasIndex(t => t.ToolCode).IsUnique();
                entity.HasIndex(t => t.IsActive);
                entity.HasIndex(t => t.IsKanban);
                entity.HasIndex(t => t.DieType);
            });

            // Configure PurchaseOrder entity
            modelBuilder.Entity<PurchaseOrder>(entity =>
            {
                entity.HasIndex(po => po.QbNumber).IsUnique();
                entity.HasIndex(po => po.Status);
            });

            // Configure PurchaseOrderTool entity
            modelBuilder.Entity<PurchaseOrderTool>(entity =>
            {
                entity.HasIndex(pot => new { pot.PurchaseOrderId, pot.ToolId }).IsUnique();

                entity.HasOne(pot => pot.PurchaseOrder)
                    .WithMany(po => po.PurchaseOrderTools)
                    .HasForeignKey(pot => pot.PurchaseOrderId)
                    .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(pot => pot.Tool)
                    .WithMany()
                    .HasForeignKey(pot => pot.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure Release entity
            modelBuilder.Entity<Release>(entity =>
            {
                entity.HasIndex(r => r.ReleaseNumber).IsUnique();
                entity.HasIndex(r => r.Status);
                entity.HasIndex(r => r.DueDate);

                entity.HasOne(r => r.PurchaseOrder)
                    .WithMany(po => po.Releases)
                    .HasForeignKey(r => r.PurchaseOrderId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure ReleaseLineItem entity
            modelBuilder.Entity<ReleaseLineItem>(entity =>
            {
                entity.HasIndex(rli => new { rli.ReleaseId, rli.ToolId }).IsUnique();

                entity.HasOne(rli => rli.Release)
                    .WithMany(r => r.LineItems)
                    .HasForeignKey(rli => rli.ReleaseId)
                    .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(rli => rli.Tool)
                    .WithMany(t => t.ReleaseLineItems)
                    .HasForeignKey(rli => rli.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure WorkOrder entity
            modelBuilder.Entity<WorkOrder>(entity =>
            {
                entity.HasIndex(wo => wo.WorkOrderNumber).IsUnique();
                entity.HasIndex(wo => new { wo.ToolId, wo.CreatedDate });
                entity.HasIndex(wo => wo.Status);

                entity.HasOne(wo => wo.Tool)
                    .WithMany(t => t.WorkOrders)
                    .HasForeignKey(wo => wo.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure InventoryLine entity
            modelBuilder.Entity<InventoryLine>(entity =>
            {
                entity.HasIndex(il => new { il.ToolId, il.InvTimestamp });

                entity.HasOne(il => il.Tool)
                    .WithMany(t => t.InventoryLines)
                    .HasForeignKey(il => il.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure Allocation entity
            modelBuilder.Entity<Allocation>(entity =>
            {
                entity.HasIndex(a => a.ReleaseLineItemId);
                entity.HasIndex(a => a.WorkOrderNumber);
                entity.HasIndex(a => new { a.ToolId, a.AllocatedDate });

                entity.HasOne(a => a.ReleaseLineItem)
                    .WithMany(rli => rli.Allocations)
                    .HasForeignKey(a => a.ReleaseLineItemId)
                    .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(a => a.Tool)
                    .WithMany()
                    .HasForeignKey(a => a.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);

                entity.HasOne(a => a.WorkOrder)
                    .WithMany(wo => wo.Allocations)
                    .HasForeignKey(a => a.WorkOrderId)
                    .OnDelete(DeleteBehavior.Restrict)
                    .IsRequired(false);

                entity.HasOne(a => a.InventoryLine)
                    .WithMany(il => il.Allocations)
                    .HasForeignKey(a => a.InventoryLineId)
                    .OnDelete(DeleteBehavior.Restrict)
                    .IsRequired(false);
            });

            // Configure MilkRunItem entity
            modelBuilder.Entity<MilkRunItem>(entity =>
            {
                entity.HasIndex(mr => mr.ReleaseLineItemId);
                entity.HasIndex(mr => mr.Status);

                entity.HasOne(mr => mr.ReleaseLineItem)
                    .WithMany(rli => rli.MilkRunItems)
                    .HasForeignKey(mr => mr.ReleaseLineItemId)
                    .OnDelete(DeleteBehavior.SetNull)
                    .IsRequired(false);

                entity.HasOne(mr => mr.Tool)
                    .WithMany()
                    .HasForeignKey(mr => mr.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);

                entity.HasOne(mr => mr.WorkOrder)
                    .WithMany(wo => wo.MilkRunItems)
                    .HasForeignKey(mr => mr.WorkOrderId)
                    .OnDelete(DeleteBehavior.Restrict)
                    .IsRequired(false);

                entity.HasOne(mr => mr.InventoryLine)
                    .WithMany(il => il.MilkRunItems)
                    .HasForeignKey(mr => mr.InventoryLineId)
                    .OnDelete(DeleteBehavior.SetNull)
                    .IsRequired(false);
            });

            // Configure WorkOrderStageLog entity
            modelBuilder.Entity<WorkOrderStageLog>(entity =>
            {
                entity.HasIndex(sl => sl.WorkOrderId);

                entity.HasOne(sl => sl.WorkOrder)
                    .WithMany(wo => wo.StageLogs)
                    .HasForeignKey(sl => sl.WorkOrderId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            // Configure ToolPriceBreak entity
            modelBuilder.Entity<ToolPriceBreak>(entity =>
            {
                entity.HasIndex(pb => new { pb.ToolId, pb.Quantity }).IsUnique();

                entity.HasOne(pb => pb.Tool)
                    .WithMany(t => t.PriceBreaks)
                    .HasForeignKey(pb => pb.ToolId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            // Configure ToolDocument entity
            modelBuilder.Entity<ToolDocument>(entity =>
            {
                entity.HasIndex(d => d.ToolId);

                entity.HasOne(d => d.Tool)
                    .WithMany(t => t.Documents)
                    .HasForeignKey(d => d.ToolId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            // Configure MaterialType entity
            modelBuilder.Entity<MaterialType>(entity =>
            {
                entity.HasIndex(m => m.Name).IsUnique();
            });

            // Configure Vendor entity
            modelBuilder.Entity<Vendor>(entity =>
            {
                entity.HasIndex(v => v.Name).IsUnique();
            });

            // Configure OutboundPurchaseOrder entity
            modelBuilder.Entity<OutboundPurchaseOrder>(entity =>
            {
                entity.HasIndex(po => po.PoNumber).IsUnique();
                entity.HasIndex(po => po.Status);
                entity.HasIndex(po => po.VendorType);
                entity.HasIndex(po => po.CreatedDate);
            });

            // Configure OutboundPurchaseOrderLine entity
            modelBuilder.Entity<OutboundPurchaseOrderLine>(entity =>
            {
                entity.HasIndex(l => l.OutboundPurchaseOrderId);
                entity.HasIndex(l => l.WorkOrderId);
                entity.HasIndex(l => l.ReceivedDate);

                entity.HasOne(l => l.OutboundPurchaseOrder)
                    .WithMany(po => po.Lines)
                    .HasForeignKey(l => l.OutboundPurchaseOrderId)
                    .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(l => l.WorkOrder)
                    .WithMany(wo => wo.OutboundPoLines)
                    .HasForeignKey(l => l.WorkOrderId)
                    .OnDelete(DeleteBehavior.Restrict);

                entity.HasOne(l => l.Tool)
                    .WithMany()
                    .HasForeignKey(l => l.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure WOFlowEvent entity
            modelBuilder.Entity<WOFlowEvent>(entity =>
            {
                entity.HasIndex(wf => wf.EventType);
                entity.HasIndex(wf => wf.WorkOrderNumber);
                entity.HasIndex(wf => wf.ReleaseId);
                entity.HasIndex(wf => wf.Timestamp);

                entity.HasOne(wf => wf.Tool)
                    .WithMany()
                    .HasForeignKey(wf => wf.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);

                entity.HasOne(wf => wf.Release)
                    .WithMany(r => r.WOFlowEvents)
                    .HasForeignKey(wf => wf.ReleaseId)
                    .OnDelete(DeleteBehavior.Restrict)
                    .IsRequired(false);

                entity.HasOne(wf => wf.WorkOrder)
                    .WithMany(wo => wo.WOFlowEvents)
                    .HasForeignKey(wf => wf.WorkOrderId)
                    .OnDelete(DeleteBehavior.Restrict)
                    .IsRequired(false);
            });

            // Configure Quote entity
            modelBuilder.Entity<Quote>(entity =>
            {
                entity.HasIndex(q => q.QuoteNumber).IsUnique();
                entity.HasIndex(q => q.Status);
                entity.HasIndex(q => q.QuoteDate);
                entity.HasIndex(q => q.GknDrawingNumber);
            });

            // Configure QuoteLineItem entity
            modelBuilder.Entity<QuoteLineItem>(entity =>
            {
                entity.HasIndex(qli => qli.QuoteId);
                entity.HasIndex(qli => qli.ToolId);

                entity.HasOne(qli => qli.Quote)
                    .WithMany(q => q.LineItems)
                    .HasForeignKey(qli => qli.QuoteId)
                    .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(qli => qli.Tool)
                    .WithMany()
                    .HasForeignKey(qli => qli.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure PdfTemplate entity
            modelBuilder.Entity<PdfTemplate>(entity =>
            {
                entity.HasIndex(t => t.Name);
                entity.HasIndex(t => t.TemplateType);
                entity.HasIndex(t => new { t.TemplateType, t.IsDefault })
                    .HasFilter("\"IsDefault\" = true")
                    .IsUnique();
            });

            // Configure Customer entity
            modelBuilder.Entity<Customer>(entity =>
            {
                entity.HasIndex(c => c.Name).IsUnique();
            });

            // Configure StockStandard entity
            modelBuilder.Entity<StockStandard>(entity =>
            {
                entity.HasIndex(s => s.Name).IsUnique();
            });

            // Configure DieTypeMapping entity
            modelBuilder.Entity<DieTypeMapping>(entity =>
            {
                entity.HasIndex(d => d.DieTypeName).IsUnique();

                entity.HasOne(d => d.StockStandard)
                    .WithMany(s => s.DieTypeMappings)
                    .HasForeignKey(d => d.StockStandardId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure User entity
            modelBuilder.Entity<User>(entity =>
            {
                entity.HasIndex(u => u.Email).IsUnique();
                entity.HasIndex(u => u.IsActive);
            });

            // Seed Stock Standards with current hardcoded values
            modelBuilder.Entity<StockStandard>().HasData(
                new StockStandard
                {
                    Id = 1,
                    Name = "Die Standard",
                    Description = "Standard stock calculation for bottle dies and bell dies. Rounds OD UP, length to NEAREST 1/8\", then adds 0.25\".",
                    OdRoundingThreshold = 3.0m,
                    OdRoundingAboveIncrement = 0.25m,
                    OdRoundingBelowIncrement = 0.125m,
                    OdRoundingDirection = "Up",
                    LengthRoundingIncrement = 0.125m,
                    LengthRoundingDirection = "Nearest",
                    LengthOffset = 0.25m,
                    IsSystem = true,
                    CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc)
                },
                new StockStandard
                {
                    Id = 2,
                    Name = "KO Pin Standard",
                    Description = "Stock calculation for knockout pins. Rounds OD UP, length to NEAREST 1/8\", then adds 2.0\" for gripping/chucking.",
                    OdRoundingThreshold = 3.0m,
                    OdRoundingAboveIncrement = 0.25m,
                    OdRoundingBelowIncrement = 0.125m,
                    OdRoundingDirection = "Up",
                    LengthRoundingIncrement = 0.125m,
                    LengthRoundingDirection = "Nearest",
                    LengthOffset = 2.0m,
                    IsSystem = true,
                    CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc)
                },
                new StockStandard
                {
                    Id = 3,
                    Name = "Insert/Punch Standard",
                    Description = "Stock calculation for inserts and punches. Rounds OD UP, length to NEAREST 1/8\", then adds 1.5\".",
                    OdRoundingThreshold = 3.0m,
                    OdRoundingAboveIncrement = 0.25m,
                    OdRoundingBelowIncrement = 0.125m,
                    OdRoundingDirection = "Up",
                    LengthRoundingIncrement = 0.125m,
                    LengthRoundingDirection = "Nearest",
                    LengthOffset = 1.5m,
                    IsSystem = true,
                    CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc)
                }
            );

            // Seed Die Type Mappings with current hardcoded values
            modelBuilder.Entity<DieTypeMapping>().HasData(
                // Die Standard mappings
                new DieTypeMapping { Id = 1, DieTypeName = "Bottle Die", StockStandardId = 1, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) },
                new DieTypeMapping { Id = 2, DieTypeName = "Bell Die", StockStandardId = 1, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) },
                // KO Pin Standard mappings
                new DieTypeMapping { Id = 3, DieTypeName = "KO Pin", StockStandardId = 2, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) },
                // Insert/Punch Standard mappings
                new DieTypeMapping { Id = 4, DieTypeName = "Insert", StockStandardId = 3, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) },
                new DieTypeMapping { Id = 5, DieTypeName = "Punch", StockStandardId = 3, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) },
                new DieTypeMapping { Id = 6, DieTypeName = "Insert Sleeve", StockStandardId = 3, CreatedDate = new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc) }
            );
        }

        public override int SaveChanges()
        {
            UpdateTimestamps();
            return base.SaveChanges();
        }

        public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default)
        {
            UpdateTimestamps();
            return base.SaveChangesAsync(cancellationToken);
        }

        private void UpdateTimestamps()
        {
            var entries = ChangeTracker.Entries()
                .Where(e => e.State == EntityState.Modified);

            foreach (var entry in entries)
            {
                if (entry.Entity is Tool tool)
                {
                    tool.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is Release release)
                {
                    release.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is MaterialType materialType)
                {
                    materialType.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is Vendor vendor)
                {
                    vendor.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is PdfTemplate pdfTemplate)
                {
                    pdfTemplate.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is Customer customer)
                {
                    customer.LastModifiedDate = DateTime.UtcNow;
                }
            }
        }
    }
}
