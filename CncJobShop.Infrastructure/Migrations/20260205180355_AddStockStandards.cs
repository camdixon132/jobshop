using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

#pragma warning disable CA1814 // Prefer jagged arrays over multidimensional

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddStockStandards : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "StockStandards",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    Name = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    Description = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    OdRoundingThreshold = table.Column<decimal>(type: "numeric", nullable: false),
                    OdRoundingAboveIncrement = table.Column<decimal>(type: "numeric", nullable: false),
                    OdRoundingBelowIncrement = table.Column<decimal>(type: "numeric", nullable: false),
                    LengthOffset = table.Column<decimal>(type: "numeric", nullable: false),
                    IsSystem = table.Column<bool>(type: "boolean", nullable: false),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_StockStandards", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "DieTypeMappings",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    DieTypeName = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    StockStandardId = table.Column<int>(type: "integer", nullable: false),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_DieTypeMappings", x => x.Id);
                    table.ForeignKey(
                        name: "FK_DieTypeMappings_StockStandards_StockStandardId",
                        column: x => x.StockStandardId,
                        principalTable: "StockStandards",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.InsertData(
                table: "StockStandards",
                columns: new[] { "Id", "CreatedDate", "Description", "IsSystem", "LengthOffset", "Name", "OdRoundingAboveIncrement", "OdRoundingBelowIncrement", "OdRoundingThreshold" },
                values: new object[,]
                {
                    { 1, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Standard stock calculation for bottle dies and bell dies. Adds 0.25\" to length.", true, 0.25m, "Die Standard", 0.25m, 0.125m, 3.0m },
                    { 2, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Stock calculation for knockout pins. Adds 2.0\" to length for gripping/chucking.", true, 2.0m, "KO Pin Standard", 0.25m, 0.125m, 3.0m },
                    { 3, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Stock calculation for inserts and punches. Adds 1.5\" to length.", true, 1.5m, "Insert/Punch Standard", 0.25m, 0.125m, 3.0m }
                });

            migrationBuilder.InsertData(
                table: "DieTypeMappings",
                columns: new[] { "Id", "CreatedDate", "DieTypeName", "StockStandardId" },
                values: new object[,]
                {
                    { 1, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Bottle Die", 1 },
                    { 2, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Bell Die", 1 },
                    { 3, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "KO Pin", 2 },
                    { 4, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Insert", 3 },
                    { 5, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Punch", 3 },
                    { 6, new DateTime(2025, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc), "Insert Sleeve", 3 }
                });

            migrationBuilder.CreateIndex(
                name: "IX_DieTypeMappings_DieTypeName",
                table: "DieTypeMappings",
                column: "DieTypeName",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_DieTypeMappings_StockStandardId",
                table: "DieTypeMappings",
                column: "StockStandardId");

            migrationBuilder.CreateIndex(
                name: "IX_StockStandards_Name",
                table: "StockStandards",
                column: "Name",
                unique: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "DieTypeMappings");

            migrationBuilder.DropTable(
                name: "StockStandards");
        }
    }
}
