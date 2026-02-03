using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddOutboundPurchaseOrders : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "OutboundPurchaseOrders",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    PoNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    VendorType = table.Column<string>(type: "character varying(20)", maxLength: 20, nullable: false),
                    VendorName = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false),
                    Status = table.Column<string>(type: "character varying(20)", maxLength: 20, nullable: false),
                    PdfData = table.Column<byte[]>(type: "bytea", nullable: true),
                    PdfFileName = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: true),
                    Notes = table.Column<string>(type: "text", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_OutboundPurchaseOrders", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "OutboundPurchaseOrderLines",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    OutboundPurchaseOrderId = table.Column<int>(type: "integer", nullable: false),
                    WorkOrderId = table.Column<int>(type: "integer", nullable: false),
                    WorkOrderNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    ToolId = table.Column<int>(type: "integer", nullable: false),
                    ToolCode = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    Quantity = table.Column<int>(type: "integer", nullable: false),
                    Description = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    LineNumber = table.Column<int>(type: "integer", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_OutboundPurchaseOrderLines", x => x.Id);
                    table.ForeignKey(
                        name: "FK_OutboundPurchaseOrderLines_OutboundPurchaseOrders_OutboundP~",
                        column: x => x.OutboundPurchaseOrderId,
                        principalTable: "OutboundPurchaseOrders",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                    table.ForeignKey(
                        name: "FK_OutboundPurchaseOrderLines_Tools_ToolId",
                        column: x => x.ToolId,
                        principalTable: "Tools",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                    table.ForeignKey(
                        name: "FK_OutboundPurchaseOrderLines_WorkOrders_WorkOrderId",
                        column: x => x.WorkOrderId,
                        principalTable: "WorkOrders",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrderLines_OutboundPurchaseOrderId",
                table: "OutboundPurchaseOrderLines",
                column: "OutboundPurchaseOrderId");

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrderLines_ToolId",
                table: "OutboundPurchaseOrderLines",
                column: "ToolId");

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrderLines_WorkOrderId",
                table: "OutboundPurchaseOrderLines",
                column: "WorkOrderId");

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrders_CreatedDate",
                table: "OutboundPurchaseOrders",
                column: "CreatedDate");

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrders_PoNumber",
                table: "OutboundPurchaseOrders",
                column: "PoNumber",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrders_Status",
                table: "OutboundPurchaseOrders",
                column: "Status");

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrders_VendorType",
                table: "OutboundPurchaseOrders",
                column: "VendorType");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "OutboundPurchaseOrderLines");

            migrationBuilder.DropTable(
                name: "OutboundPurchaseOrders");
        }
    }
}
