using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddMasterToolEntities : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "MasterTools",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    PartNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    Revision = table.Column<string>(type: "character varying(10)", maxLength: 10, nullable: true),
                    DieType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: true),
                    FinishOdMm = table.Column<decimal>(type: "numeric", nullable: true),
                    FinishLengthMm = table.Column<decimal>(type: "numeric", nullable: true),
                    SteamGrooveCount = table.Column<int>(type: "integer", nullable: true),
                    AdditionalFeatures = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: true),
                    BladesCost = table.Column<decimal>(type: "numeric", nullable: true),
                    QuoteNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: true),
                    QuoteDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: true),
                    QuotedBy = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: true),
                    PoReceived = table.Column<bool>(type: "boolean", nullable: false),
                    Type = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: true),
                    IsActive = table.Column<bool>(type: "boolean", nullable: false),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false),
                    LastModifiedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_MasterTools", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "MasterToolPriceBreaks",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    MasterToolId = table.Column<int>(type: "integer", nullable: false),
                    Quantity = table.Column<int>(type: "integer", nullable: false),
                    Price = table.Column<decimal>(type: "numeric", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_MasterToolPriceBreaks", x => x.Id);
                    table.ForeignKey(
                        name: "FK_MasterToolPriceBreaks_MasterTools_MasterToolId",
                        column: x => x.MasterToolId,
                        principalTable: "MasterTools",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateIndex(
                name: "IX_MasterToolPriceBreaks_MasterToolId_Quantity",
                table: "MasterToolPriceBreaks",
                columns: new[] { "MasterToolId", "Quantity" },
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_MasterTools_DieType",
                table: "MasterTools",
                column: "DieType");

            migrationBuilder.CreateIndex(
                name: "IX_MasterTools_IsActive",
                table: "MasterTools",
                column: "IsActive");

            migrationBuilder.CreateIndex(
                name: "IX_MasterTools_PartNumber",
                table: "MasterTools",
                column: "PartNumber",
                unique: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "MasterToolPriceBreaks");

            migrationBuilder.DropTable(
                name: "MasterTools");
        }
    }
}
