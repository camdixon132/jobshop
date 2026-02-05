using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddQbJobFields : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<string>(
                name: "CustomerPoNumber",
                table: "PurchaseOrders",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropColumn(
                name: "CustomerPoNumber",
                table: "PurchaseOrders");
        }
    }
}
