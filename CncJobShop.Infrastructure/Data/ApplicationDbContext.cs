using CncJobShop.Domain.Entities;
using Microsoft.EntityFrameworkCore;
using System.Collections.Generic;
using System.Reflection.Emit;

namespace CncJobShop.Infrastructure.Data
{
    /// <summary>
    /// Database context - this is the bridge between your C# code and PostgreSQL.
    /// DbContext manages:
    /// - Database connections
    /// - Querying data (LINQ to SQL)
    /// - Saving changes (transactions)
    /// - Change tracking
    /// 
    /// Think of this as the "manager" that talks to your database.
    /// </summary>
    public class ApplicationDbContext : DbContext
    {
        /// <summary>
        /// Constructor - receives configuration from dependency injection
        /// </summary>
        public ApplicationDbContext(DbContextOptions<ApplicationDbContext> options)
            : base(options)
        {
        }

        // DbSet properties - each one represents a table in the database
        // You query these like: _context.Tools.Where(t => t.IsActive)

        /// <summary>
        /// Tools table (tblTools in your Excel)
        /// </summary>
        public DbSet<Tool> Tools { get; set; } = null!;

        /// <summary>
        /// Purchase Orders table
        /// </summary>
        public DbSet<PurchaseOrder> PurchaseOrders { get; set; } = null!;

        /// <summary>
        /// Releases table (tblReleases in your Excel)
        /// </summary>
        public DbSet<Release> Releases { get; set; } = null!;

        /// <summary>
        /// Release Line Items table
        /// </summary>
        public DbSet<ReleaseLineItem> ReleaseLineItems { get; set; } = null!;

        /// <summary>
        /// Work Orders table (tblWorkOrders in your Excel)
        /// </summary>
        public DbSet<WorkOrder> WorkOrders { get; set; } = null!;

        /// <summary>
        /// Inventory Lines table (tblInvMaster in your Excel)
        /// </summary>
        public DbSet<InventoryLine> InventoryLines { get; set; } = null!;

        /// <summary>
        /// Allocations table (tblAllocations in your Excel)
        /// </summary>
        public DbSet<Allocation> Allocations { get; set; } = null!;

        /// <summary>
        /// Milk Run Items table (tblMilkRun in your Excel)
        /// </summary>
        public DbSet<MilkRunItem> MilkRunItems { get; set; } = null!;

        /// <summary>
        /// WO Flow Events table (tblWOFlow in your Excel)
        /// </summary>
        public DbSet<WOFlowEvent> WOFlowEvents { get; set; } = null!;

        /// <summary>
        /// Work Order Stage Logs - audit trail of stage transitions
        /// </summary>
        public DbSet<WorkOrderStageLog> WorkOrderStageLogs { get; set; } = null!;

        public DbSet<MasterTool> MasterTools { get; set; } = null!;

        public DbSet<MasterToolPriceBreak> MasterToolPriceBreaks { get; set; } = null!;

        public DbSet<MasterToolDocument> MasterToolDocuments { get; set; } = null!;

        public DbSet<MaterialType> MaterialTypes { get; set; } = null!;

        public DbSet<OutboundPurchaseOrder> OutboundPurchaseOrders { get; set; } = null!;
        public DbSet<OutboundPurchaseOrderLine> OutboundPurchaseOrderLines { get; set; } = null!;

        /// <summary>
        /// OnModelCreating - this is where we configure relationships, indexes, and constraints
        /// Think of this as defining the "rules" for how tables relate to each other
        /// </summary>
        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            base.OnModelCreating(modelBuilder);

            // Configure Tool entity
            modelBuilder.Entity<Tool>(entity =>
            {
                // Create unique index on ToolCode (can't have duplicate tool codes)
                entity.HasIndex(t => t.ToolCode).IsUnique();

                // Create index for active tools (for faster queries)
                entity.HasIndex(t => t.IsActive);
            });

            // Configure PurchaseOrder entity
            modelBuilder.Entity<PurchaseOrder>(entity =>
            {
                // QB Number must be unique
                entity.HasIndex(po => po.QbNumber).IsUnique();

                // Index for querying by status
                entity.HasIndex(po => po.Status);
            });

            // Configure Release entity
            modelBuilder.Entity<Release>(entity =>
            {
                // Release Number should be unique
                entity.HasIndex(r => r.ReleaseNumber).IsUnique();

                // Index for querying by status and due date
                entity.HasIndex(r => r.Status);
                entity.HasIndex(r => r.DueDate);

                // Configure relationship: Release belongs to PurchaseOrder
                entity.HasOne(r => r.PurchaseOrder)
                    .WithMany(po => po.Releases)
                    .HasForeignKey(r => r.PurchaseOrderId)
                    .OnDelete(DeleteBehavior.Restrict); // Don't cascade delete
            });

            // Configure ReleaseLineItem entity
            modelBuilder.Entity<ReleaseLineItem>(entity =>
            {
                // One Release can have only one line item per Tool
                entity.HasIndex(rli => new { rli.ReleaseId, rli.ToolId }).IsUnique();

                // Relationships
                entity.HasOne(rli => rli.Release)
                    .WithMany(r => r.LineItems)
                    .HasForeignKey(rli => rli.ReleaseId)
                    .OnDelete(DeleteBehavior.Cascade); // Delete line items if release is deleted

                entity.HasOne(rli => rli.Tool)
                    .WithMany(t => t.ReleaseLineItems)
                    .HasForeignKey(rli => rli.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure WorkOrder entity
            modelBuilder.Entity<WorkOrder>(entity =>
            {
                // Work Order Number must be unique
                entity.HasIndex(wo => wo.WorkOrderNumber).IsUnique();

                // Index for FIFO queries (tool + created date)
                entity.HasIndex(wo => new { wo.ToolId, wo.CreatedDate });

                // Index for status
                entity.HasIndex(wo => wo.Status);

                // Relationship
                entity.HasOne(wo => wo.Tool)
                    .WithMany(t => t.WorkOrders)
                    .HasForeignKey(wo => wo.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure InventoryLine entity
            modelBuilder.Entity<InventoryLine>(entity =>
            {
                // Index for FIFO queries (tool + timestamp)
                entity.HasIndex(il => new { il.ToolId, il.InvTimestamp });

                // Relationship
                entity.HasOne(il => il.Tool)
                    .WithMany(t => t.InventoryLines)
                    .HasForeignKey(il => il.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);
            });

            // Configure Allocation entity
            modelBuilder.Entity<Allocation>(entity =>
            {
                // Indexes for querying allocations
                entity.HasIndex(a => a.ReleaseLineItemId);
                entity.HasIndex(a => a.WorkOrderNumber);
                entity.HasIndex(a => new { a.ToolId, a.AllocatedDate });

                // Relationships
                entity.HasOne(a => a.ReleaseLineItem)
                    .WithMany(rli => rli.Allocations)
                    .HasForeignKey(a => a.ReleaseLineItemId)
                    .OnDelete(DeleteBehavior.Cascade); // Delete allocations if release line is deleted

                entity.HasOne(a => a.Tool)
                    .WithMany()
                    .HasForeignKey(a => a.ToolId)
                    .OnDelete(DeleteBehavior.Restrict);

                // Optional relationships (nullable foreign keys)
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
                // Indexes
                entity.HasIndex(mr => mr.ReleaseLineItemId);
                entity.HasIndex(mr => mr.Status);

                // Relationships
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

            // Configure MasterTool entity
            modelBuilder.Entity<MasterTool>(entity =>
            {
                entity.HasIndex(mt => mt.PartNumber).IsUnique();
                entity.HasIndex(mt => mt.DieType);
                entity.HasIndex(mt => mt.IsActive);
            });

            // Configure MasterToolPriceBreak entity
            modelBuilder.Entity<MasterToolPriceBreak>(entity =>
            {
                entity.HasIndex(pb => new { pb.MasterToolId, pb.Quantity }).IsUnique();

                entity.HasOne(pb => pb.MasterTool)
                    .WithMany(mt => mt.PriceBreaks)
                    .HasForeignKey(pb => pb.MasterToolId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            // Configure MasterToolDocument entity
            modelBuilder.Entity<MasterToolDocument>(entity =>
            {
                entity.HasIndex(d => d.MasterToolId);

                entity.HasOne(d => d.MasterTool)
                    .WithMany(mt => mt.Documents)
                    .HasForeignKey(d => d.MasterToolId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            // Configure MaterialType entity
            modelBuilder.Entity<MaterialType>(entity =>
            {
                entity.HasIndex(m => m.Name).IsUnique();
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
                // Indexes for querying events
                entity.HasIndex(wf => wf.EventType);
                entity.HasIndex(wf => wf.WorkOrderNumber);
                entity.HasIndex(wf => wf.ReleaseId);
                entity.HasIndex(wf => wf.Timestamp);

                // Relationships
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
        }

        /// <summary>
        /// Override SaveChanges to automatically update LastModifiedDate fields
        /// This runs before any changes are saved to the database
        /// </summary>
        public override int SaveChanges()
        {
            UpdateTimestamps();
            return base.SaveChanges();
        }

        /// <summary>
        /// Async version of SaveChanges
        /// </summary>
        public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default)
        {
            UpdateTimestamps();
            return base.SaveChangesAsync(cancellationToken);
        }

        /// <summary>
        /// Helper method to update timestamps on modified entities
        /// </summary>
        private void UpdateTimestamps()
        {
            var entries = ChangeTracker.Entries()
                .Where(e => e.State == EntityState.Modified);

            foreach (var entry in entries)
            {
                // Update LastModifiedDate for tools
                if (entry.Entity is Tool tool)
                {
                    tool.LastModifiedDate = DateTime.UtcNow;
                }
                // Update LastModifiedDate for releases
                else if (entry.Entity is Release release)
                {
                    release.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is MasterTool masterTool)
                {
                    masterTool.LastModifiedDate = DateTime.UtcNow;
                }
                else if (entry.Entity is MaterialType materialType)
                {
                    materialType.LastModifiedDate = DateTime.UtcNow;
                }
            }
        }
    }
}