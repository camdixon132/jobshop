using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

namespace CncJobShop.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class MergeMasterToolIntoTool : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            // Step 1: Add new columns to Tools table
            migrationBuilder.AddColumn<bool>(
                name: "IsKanban",
                table: "Tools",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<string>(
                name: "Revision",
                table: "Tools",
                type: "character varying(10)",
                maxLength: 10,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "DieType",
                table: "Tools",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);

            migrationBuilder.AddColumn<decimal>(
                name: "FinishOdMm",
                table: "Tools",
                type: "numeric",
                nullable: true);

            migrationBuilder.AddColumn<decimal>(
                name: "FinishLengthMm",
                table: "Tools",
                type: "numeric",
                nullable: true);

            migrationBuilder.AddColumn<int>(
                name: "SteamGrooveCount",
                table: "Tools",
                type: "integer",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "AdditionalFeatures",
                table: "Tools",
                type: "character varying(200)",
                maxLength: 200,
                nullable: true);

            migrationBuilder.AddColumn<decimal>(
                name: "BladesCost",
                table: "Tools",
                type: "numeric",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "QuoteNumber",
                table: "Tools",
                type: "character varying(50)",
                maxLength: 50,
                nullable: true);

            migrationBuilder.AddColumn<DateTime>(
                name: "QuoteDate",
                table: "Tools",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "QuotedBy",
                table: "Tools",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);

            migrationBuilder.AddColumn<bool>(
                name: "PoReceived",
                table: "Tools",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<string>(
                name: "Type",
                table: "Tools",
                type: "character varying(100)",
                maxLength: 100,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "MaterialType",
                table: "Tools",
                type: "character varying(50)",
                maxLength: 50,
                nullable: false,
                defaultValue: "H13");

            // Step 2: Mark all existing tools as Kanban (they came from the Kanban Tool Master sheet)
            migrationBuilder.Sql(@"UPDATE ""Tools"" SET ""IsKanban"" = true, ""MaterialType"" = 'H13';");

            // Step 3: Merge MasterTool spec data into matching Tool records
            // Match where MasterTool.PartNumber starts with Tool.ToolCode (case-insensitive)
            migrationBuilder.Sql(@"
                UPDATE ""Tools"" t
                SET
                    ""Revision"" = mt.""Revision"",
                    ""DieType"" = mt.""DieType"",
                    ""FinishOdMm"" = mt.""FinishOdMm"",
                    ""FinishLengthMm"" = mt.""FinishLengthMm"",
                    ""SteamGrooveCount"" = mt.""SteamGrooveCount"",
                    ""AdditionalFeatures"" = mt.""AdditionalFeatures"",
                    ""BladesCost"" = mt.""BladesCost"",
                    ""QuoteNumber"" = mt.""QuoteNumber"",
                    ""QuoteDate"" = mt.""QuoteDate"",
                    ""QuotedBy"" = mt.""QuotedBy"",
                    ""PoReceived"" = mt.""PoReceived"",
                    ""Type"" = mt.""Type"",
                    ""MaterialType"" = mt.""MaterialType""
                FROM ""MasterTools"" mt
                WHERE LOWER(TRIM(mt.""PartNumber"")) LIKE LOWER(TRIM(t.""ToolCode"")) || '%';
            ");

            // Step 4: Insert unmatched MasterTools as new non-Kanban tools
            migrationBuilder.Sql(@"
                INSERT INTO ""Tools"" (
                    ""ToolCode"", ""Description"", ""IsActive"", ""IsKanban"",
                    ""MinStockPolicy"", ""MaxStock"", ""CreatedDate"",
                    ""Revision"", ""DieType"", ""FinishOdMm"", ""FinishLengthMm"",
                    ""SteamGrooveCount"", ""AdditionalFeatures"", ""BladesCost"",
                    ""QuoteNumber"", ""QuoteDate"", ""QuotedBy"", ""PoReceived"",
                    ""Type"", ""MaterialType""
                )
                SELECT
                    mt.""PartNumber"", '', mt.""IsActive"", false,
                    '0', 0, mt.""CreatedDate"",
                    mt.""Revision"", mt.""DieType"", mt.""FinishOdMm"", mt.""FinishLengthMm"",
                    mt.""SteamGrooveCount"", mt.""AdditionalFeatures"", mt.""BladesCost"",
                    mt.""QuoteNumber"", mt.""QuoteDate"", mt.""QuotedBy"", mt.""PoReceived"",
                    mt.""Type"", mt.""MaterialType""
                FROM ""MasterTools"" mt
                WHERE NOT EXISTS (
                    SELECT 1 FROM ""Tools"" t
                    WHERE LOWER(TRIM(mt.""PartNumber"")) LIKE LOWER(TRIM(t.""ToolCode"")) || '%'
                );
            ");

            // Step 5: Create new ToolPriceBreaks table and migrate data
            migrationBuilder.CreateTable(
                name: "ToolPriceBreaks",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    ToolId = table.Column<int>(type: "integer", nullable: false),
                    Quantity = table.Column<int>(type: "integer", nullable: false),
                    Price = table.Column<decimal>(type: "numeric", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_ToolPriceBreaks", x => x.Id);
                    table.ForeignKey(
                        name: "FK_ToolPriceBreaks_Tools_ToolId",
                        column: x => x.ToolId,
                        principalTable: "Tools",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                });

            // Migrate price breaks: map MasterToolId → ToolId via PartNumber↔ToolCode match
            migrationBuilder.Sql(@"
                INSERT INTO ""ToolPriceBreaks"" (""ToolId"", ""Quantity"", ""Price"")
                SELECT t.""Id"", pb.""Quantity"", pb.""Price""
                FROM ""MasterToolPriceBreaks"" pb
                JOIN ""MasterTools"" mt ON pb.""MasterToolId"" = mt.""Id""
                JOIN ""Tools"" t ON LOWER(TRIM(t.""ToolCode"")) = LOWER(TRIM(mt.""PartNumber""))
                    OR LOWER(TRIM(mt.""PartNumber"")) LIKE LOWER(TRIM(t.""ToolCode"")) || '%';
            ");

            // Step 6: Create new ToolDocuments table and migrate data
            migrationBuilder.CreateTable(
                name: "ToolDocuments",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    ToolId = table.Column<int>(type: "integer", nullable: false),
                    FileName = table.Column<string>(type: "character varying(255)", maxLength: 255, nullable: false),
                    FilePath = table.Column<string>(type: "character varying(1000)", maxLength: 1000, nullable: false),
                    DocumentType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    Description = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    UploadDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_ToolDocuments", x => x.Id);
                    table.ForeignKey(
                        name: "FK_ToolDocuments_Tools_ToolId",
                        column: x => x.ToolId,
                        principalTable: "Tools",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                });

            // Migrate documents: map MasterToolId → ToolId via PartNumber↔ToolCode match
            migrationBuilder.Sql(@"
                INSERT INTO ""ToolDocuments"" (""ToolId"", ""FileName"", ""FilePath"", ""DocumentType"", ""Description"", ""UploadDate"")
                SELECT t.""Id"", md.""FileName"", md.""FilePath"", md.""DocumentType"", md.""Description"", md.""UploadDate""
                FROM ""MasterToolDocuments"" md
                JOIN ""MasterTools"" mt ON md.""MasterToolId"" = mt.""Id""
                JOIN ""Tools"" t ON LOWER(TRIM(t.""ToolCode"")) = LOWER(TRIM(mt.""PartNumber""))
                    OR LOWER(TRIM(mt.""PartNumber"")) LIKE LOWER(TRIM(t.""ToolCode"")) || '%';
            ");

            // Step 7: Drop old MasterTool tables
            migrationBuilder.DropTable(
                name: "MasterToolDocuments");

            migrationBuilder.DropTable(
                name: "MasterToolPriceBreaks");

            migrationBuilder.DropTable(
                name: "MasterTools");

            // Step 8: Add indexes
            migrationBuilder.CreateIndex(
                name: "IX_Tools_DieType",
                table: "Tools",
                column: "DieType");

            migrationBuilder.CreateIndex(
                name: "IX_Tools_IsKanban",
                table: "Tools",
                column: "IsKanban");

            migrationBuilder.CreateIndex(
                name: "IX_ToolDocuments_ToolId",
                table: "ToolDocuments",
                column: "ToolId");

            migrationBuilder.CreateIndex(
                name: "IX_ToolPriceBreaks_ToolId_Quantity",
                table: "ToolPriceBreaks",
                columns: new[] { "ToolId", "Quantity" },
                unique: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "ToolDocuments");

            migrationBuilder.DropTable(
                name: "ToolPriceBreaks");

            migrationBuilder.DropIndex(
                name: "IX_Tools_DieType",
                table: "Tools");

            migrationBuilder.DropIndex(
                name: "IX_Tools_IsKanban",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "AdditionalFeatures",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "BladesCost",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "DieType",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "FinishLengthMm",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "FinishOdMm",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "IsKanban",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "MaterialType",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "PoReceived",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "QuoteDate",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "QuoteNumber",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "QuotedBy",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "Revision",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "SteamGrooveCount",
                table: "Tools");

            migrationBuilder.DropColumn(
                name: "Type",
                table: "Tools");

            migrationBuilder.CreateTable(
                name: "MasterTools",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    AdditionalFeatures = table.Column<string>(type: "character varying(200)", maxLength: 200, nullable: true),
                    BladesCost = table.Column<decimal>(type: "numeric", nullable: true),
                    CreatedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false),
                    DieType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: true),
                    FinishLengthMm = table.Column<decimal>(type: "numeric", nullable: true),
                    FinishOdMm = table.Column<decimal>(type: "numeric", nullable: true),
                    IsActive = table.Column<bool>(type: "boolean", nullable: false),
                    LastModifiedDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: true),
                    MaterialType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    PartNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    PoReceived = table.Column<bool>(type: "boolean", nullable: false),
                    QuoteDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: true),
                    QuoteNumber = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: true),
                    QuotedBy = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: true),
                    Revision = table.Column<string>(type: "character varying(10)", maxLength: 10, nullable: true),
                    SteamGrooveCount = table.Column<int>(type: "integer", nullable: true),
                    Type = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_MasterTools", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "MasterToolDocuments",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    MasterToolId = table.Column<int>(type: "integer", nullable: false),
                    Description = table.Column<string>(type: "character varying(500)", maxLength: 500, nullable: true),
                    DocumentType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    FileName = table.Column<string>(type: "character varying(255)", maxLength: 255, nullable: false),
                    FilePath = table.Column<string>(type: "character varying(1000)", maxLength: 1000, nullable: false),
                    UploadDate = table.Column<DateTime>(type: "timestamp with time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_MasterToolDocuments", x => x.Id);
                    table.ForeignKey(
                        name: "FK_MasterToolDocuments_MasterTools_MasterToolId",
                        column: x => x.MasterToolId,
                        principalTable: "MasterTools",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateTable(
                name: "MasterToolPriceBreaks",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    MasterToolId = table.Column<int>(type: "integer", nullable: false),
                    Price = table.Column<decimal>(type: "numeric", nullable: false),
                    Quantity = table.Column<int>(type: "integer", nullable: false)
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
                name: "IX_MasterToolDocuments_MasterToolId",
                table: "MasterToolDocuments",
                column: "MasterToolId");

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
    }
}
