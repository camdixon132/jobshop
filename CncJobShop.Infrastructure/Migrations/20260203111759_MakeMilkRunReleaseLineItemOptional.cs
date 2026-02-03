using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class MakeMilkRunReleaseLineItemOptional : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropForeignKey(
                name: "FK_MilkRunItems_ReleaseLineItems_ReleaseLineItemId",
                table: "MilkRunItems");

            migrationBuilder.AlterColumn<int>(
                name: "ReleaseLineItemId",
                table: "MilkRunItems",
                type: "integer",
                nullable: true,
                oldClrType: typeof(int),
                oldType: "integer");

            migrationBuilder.AddForeignKey(
                name: "FK_MilkRunItems_ReleaseLineItems_ReleaseLineItemId",
                table: "MilkRunItems",
                column: "ReleaseLineItemId",
                principalTable: "ReleaseLineItems",
                principalColumn: "Id",
                onDelete: ReferentialAction.SetNull);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropForeignKey(
                name: "FK_MilkRunItems_ReleaseLineItems_ReleaseLineItemId",
                table: "MilkRunItems");

            migrationBuilder.AlterColumn<int>(
                name: "ReleaseLineItemId",
                table: "MilkRunItems",
                type: "integer",
                nullable: false,
                defaultValue: 0,
                oldClrType: typeof(int),
                oldType: "integer",
                oldNullable: true);

            migrationBuilder.AddForeignKey(
                name: "FK_MilkRunItems_ReleaseLineItems_ReleaseLineItemId",
                table: "MilkRunItems",
                column: "ReleaseLineItemId",
                principalTable: "ReleaseLineItems",
                principalColumn: "Id",
                onDelete: ReferentialAction.Cascade);
        }
    }
}
