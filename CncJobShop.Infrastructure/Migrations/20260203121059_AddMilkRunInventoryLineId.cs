using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddMilkRunInventoryLineId : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<int>(
                name: "InventoryLineId",
                table: "MilkRunItems",
                type: "integer",
                nullable: true);

            migrationBuilder.CreateIndex(
                name: "IX_MilkRunItems_InventoryLineId",
                table: "MilkRunItems",
                column: "InventoryLineId");

            migrationBuilder.AddForeignKey(
                name: "FK_MilkRunItems_InventoryLines_InventoryLineId",
                table: "MilkRunItems",
                column: "InventoryLineId",
                principalTable: "InventoryLines",
                principalColumn: "Id",
                onDelete: ReferentialAction.SetNull);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropForeignKey(
                name: "FK_MilkRunItems_InventoryLines_InventoryLineId",
                table: "MilkRunItems");

            migrationBuilder.DropIndex(
                name: "IX_MilkRunItems_InventoryLineId",
                table: "MilkRunItems");

            migrationBuilder.DropColumn(
                name: "InventoryLineId",
                table: "MilkRunItems");
        }
    }
}
