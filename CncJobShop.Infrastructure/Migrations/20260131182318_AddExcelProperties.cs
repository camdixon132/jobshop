using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddExcelProperties : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<string>(
                name: "AltNumber",
                table: "WorkOrders",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);

            migrationBuilder.AddColumn<DateTime>(
                name: "DoneDate",
                table: "WorkOrders",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "DoneDisposition",
                table: "WorkOrders",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);

            migrationBuilder.AddColumn<DateTime>(
                name: "DueDate",
                table: "WorkOrders",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.AddColumn<int>(
                name: "LineNumber",
                table: "WorkOrders",
                type: "integer",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "OrderType",
                table: "WorkOrders",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "OutsideVendor",
                table: "WorkOrders",
                type: "character varying(200)",
                maxLength: 200,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "QbJobNumber",
                table: "WorkOrders",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "Stage",
                table: "WorkOrders",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);

            migrationBuilder.AddColumn<DateTime>(
                name: "StageDate",
                table: "WorkOrders",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "StageNotes",
                table: "WorkOrders",
                type: "text",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "WoParent",
                table: "WorkOrders",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "QbJobNumber",
                table: "Tools",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropColumn(
                name: "AltNumber",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "DoneDate",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "DoneDisposition",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "DueDate",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "LineNumber",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "OrderType",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "OutsideVendor",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "QbJobNumber",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "Stage",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "StageDate",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "StageNotes",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "WoParent",
                table: "WorkOrders");

            migrationBuilder.DropColumn(
                name: "QbJobNumber",
                table: "Tools");
        }
    }
}
