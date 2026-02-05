using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class AddPdfTemplates : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "PdfTemplates",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    Name = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    TemplateType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    IsDefault = table.Column<bool>(type: "boolean", nullable: false),
                    IsSystemTemplate = table.Column<bool>(type: "boolean", nullable: false),
                    MarginTop = table.Column<float>(type: "real", nullable: false),
                    MarginBottom = table.Column<float>(type: "real", nullable: false),
                    MarginLeft = table.Column<float>(type: "real", nullable: false),
                    MarginRight = table.Column<float>(type: "real", nullable: false),
                    CompanyName = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: false),
                    CompanyNameFontFamily = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    CompanyNameFontSize = table.Column<int>(type: "integer", nullable: false),
                    Tagline = table.Column<string>(type: "character varying(300)", maxLength: 300, nullable: true),
                    Subtitle = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    TitleFontFamily = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    TitleFontSize = table.Column<int>(type: "integer", nullable: false),
                    BodyFontFamily = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    BodyFontSize = table.Column<int>(type: "integer", nullable: false),
                    HeaderLineColor = table.Column<string>(type: "character varying(9)", maxLength: 9, nullable: false),
                    HeaderLineThickness = table.Column<float>(type: "real", nullable: false),
                    FooterLineColor = table.Column<string>(type: "character varying(9)", maxLength: 9, nullable: false),
                    FooterLineThickness = table.Column<float>(type: "real", nullable: false),
                    TableHeaderBackground = table.Column<string>(type: "character varying(9)", maxLength: 9, nullable: false),
                    FooterAddressLine1 = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: false),
                    FooterAddressLine2 = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: false),
                    FooterPhone = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    FooterFax = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    FooterWebsite = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: true),
                    FooterEmail = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: true),
                    ExwLocation = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: false),
                    DefaultPaymentTerms = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    CreditCardNote = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    StpFileNote = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    ExtendedProperties = table.Column<string>(type: "jsonb", nullable: true),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false),
                    LastModifiedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_PdfTemplates", x => x.Id);
                });

            migrationBuilder.CreateIndex(
                name: "IX_PdfTemplates_Name",
                table: "PdfTemplates",
                column: "Name");

            migrationBuilder.CreateIndex(
                name: "IX_PdfTemplates_TemplateType",
                table: "PdfTemplates",
                column: "TemplateType");

            migrationBuilder.CreateIndex(
                name: "IX_PdfTemplates_TemplateType_IsDefault",
                table: "PdfTemplates",
                columns: new[] { "TemplateType", "IsDefault" },
                unique: true,
                filter: "\"IsDefault\" = true");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "PdfTemplates");
        }
    }
}
