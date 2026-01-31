using CncJobShop.Domain.Entities;

namespace CncJobShop.Infrastructure.Data
{
    public static class DbSeeder
    {
        public static void SeedData(ApplicationDbContext context)
        {
            // Only seed if database is empty
            if (context.Tools.Any())
                return;

            Console.WriteLine("Seeding database with sample tools...");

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

            Console.WriteLine($"Seeded {tools.Count} tools successfully.");
        }
    }
}