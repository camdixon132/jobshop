using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddReceivingToPoLines : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<int>(
                name: "ReceivedQuantity",
                table: "OutboundPurchaseOrderLines",
                type: "integer",
                nullable: false,
                defaultValue: 0);

            migrationBuilder.AddColumn<DateTime>(
                name: "ReceivedDate",
                table: "OutboundPurchaseOrderLines",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.CreateIndex(
                name: "IX_OutboundPurchaseOrderLines_ReceivedDate",
                table: "OutboundPurchaseOrderLines",
                column: "ReceivedDate");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropIndex(
                name: "IX_OutboundPurchaseOrderLines_ReceivedDate",
                table: "OutboundPurchaseOrderLines");

            migrationBuilder.DropColumn(
                name: "ReceivedQuantity",
                table: "OutboundPurchaseOrderLines");

            migrationBuilder.DropColumn(
                name: "ReceivedDate",
                table: "OutboundPurchaseOrderLines");
        }
    }
}
