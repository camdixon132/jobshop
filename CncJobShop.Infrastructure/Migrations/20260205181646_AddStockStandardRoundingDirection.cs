using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddStockStandardRoundingDirection : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<string>(
                name: "LengthRoundingDirection",
                table: "StockStandards",
                type: "text",
                nullable: false,
                defaultValue: "");

            migrationBuilder.AddColumn<decimal>(
                name: "LengthRoundingIncrement",
                table: "StockStandards",
                type: "numeric",
                nullable: false,
                defaultValue: 0m);

            migrationBuilder.AddColumn<string>(
                name: "OdRoundingDirection",
                table: "StockStandards",
                type: "text",
                nullable: false,
                defaultValue: "");

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 1,
                columns: new[] { "Description", "LengthRoundingDirection", "LengthRoundingIncrement", "OdRoundingDirection" },
                values: new object[] { "Standard stock calculation for bottle dies and bell dies. Rounds OD UP, length to NEAREST 1/8\", then adds 0.25\".", "Nearest", 0.125m, "Up" });

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 2,
                columns: new[] { "Description", "LengthRoundingDirection", "LengthRoundingIncrement", "OdRoundingDirection" },
                values: new object[] { "Stock calculation for knockout pins. Rounds OD UP, length to NEAREST 1/8\", then adds 2.0\" for gripping/chucking.", "Nearest", 0.125m, "Up" });

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 3,
                columns: new[] { "Description", "LengthRoundingDirection", "LengthRoundingIncrement", "OdRoundingDirection" },
                values: new object[] { "Stock calculation for inserts and punches. Rounds OD UP, length to NEAREST 1/8\", then adds 1.5\".", "Nearest", 0.125m, "Up" });
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropColumn(
                name: "LengthRoundingDirection",
                table: "StockStandards");

            migrationBuilder.DropColumn(
                name: "LengthRoundingIncrement",
                table: "StockStandards");

            migrationBuilder.DropColumn(
                name: "OdRoundingDirection",
                table: "StockStandards");

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 1,
                column: "Description",
                value: "Standard stock calculation for bottle dies and bell dies. Adds 0.25\" to length.");

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 2,
                column: "Description",
                value: "Stock calculation for knockout pins. Adds 2.0\" to length for gripping/chucking.");

            migrationBuilder.UpdateData(
                table: "StockStandards",
                keyColumn: "Id",
                keyValue: 3,
                column: "Description",
                value: "Stock calculation for inserts and punches. Adds 1.5\" to length.");
        }
    }
}
