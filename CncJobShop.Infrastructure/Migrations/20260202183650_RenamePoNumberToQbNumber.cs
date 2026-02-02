using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class RenamePoNumberToQbNumber : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.RenameColumn(
                name: "PoNumber",
                table: "PurchaseOrders",
                newName: "QbNumber");

            migrationBuilder.RenameIndex(
                name: "IX_PurchaseOrders_PoNumber",
                table: "PurchaseOrders",
                newName: "IX_PurchaseOrders_QbNumber");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.RenameColumn(
                name: "QbNumber",
                table: "PurchaseOrders",
                newName: "PoNumber");

            migrationBuilder.RenameIndex(
                name: "IX_PurchaseOrders_QbNumber",
                table: "PurchaseOrders",
                newName: "IX_PurchaseOrders_PoNumber");
        }
    }
}
