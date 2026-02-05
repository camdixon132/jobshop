-- Add Quote and QuoteLineItem tables
-- Run this script against your PostgreSQL database

-- Create Quotes table
CREATE TABLE IF NOT EXISTS "Quotes" (
    "Id" SERIAL PRIMARY KEY,
    "QuoteNumber" VARCHAR(50) NOT NULL,
    "QuoteDate" TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT CURRENT_TIMESTAMP,
    "QuotedBy" VARCHAR(100),
    "CustomerName" VARCHAR(100) DEFAULT 'GKN Automotive',
    "GknDrawingNumber" VARCHAR(50),
    "Status" VARCHAR(20) NOT NULL DEFAULT 'DRAFT',
    "PoReceived" BOOLEAN NOT NULL DEFAULT FALSE,
    "PoNumber" VARCHAR(50),
    "PoReceivedDate" TIMESTAMP WITH TIME ZONE,
    "Notes" VARCHAR(1000),
    "CreatedDate" TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT CURRENT_TIMESTAMP,
    "LastModifiedDate" TIMESTAMP WITH TIME ZONE
);

-- Create unique index on QuoteNumber
CREATE UNIQUE INDEX IF NOT EXISTS "IX_Quotes_QuoteNumber" ON "Quotes" ("QuoteNumber");

-- Create index on Status
CREATE INDEX IF NOT EXISTS "IX_Quotes_Status" ON "Quotes" ("Status");

-- Create index on QuoteDate
CREATE INDEX IF NOT EXISTS "IX_Quotes_QuoteDate" ON "Quotes" ("QuoteDate");

-- Create index on GknDrawingNumber
CREATE INDEX IF NOT EXISTS "IX_Quotes_GknDrawingNumber" ON "Quotes" ("GknDrawingNumber");

-- Create QuoteLineItems table
CREATE TABLE IF NOT EXISTS "QuoteLineItems" (
    "Id" SERIAL PRIMARY KEY,
    "QuoteId" INTEGER NOT NULL REFERENCES "Quotes" ("Id") ON DELETE CASCADE,
    "ToolId" INTEGER NOT NULL REFERENCES "Tools" ("Id") ON DELETE RESTRICT,
    "Quantity" INTEGER NOT NULL DEFAULT 1,
    "UnitPrice" DECIMAL(18, 2) NOT NULL DEFAULT 0,
    "TotalMaterialCost" DECIMAL(18, 2),
    "Notes" VARCHAR(500),
    "CreatedDate" TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- Create index on QuoteId
CREATE INDEX IF NOT EXISTS "IX_QuoteLineItems_QuoteId" ON "QuoteLineItems" ("QuoteId");

-- Create index on ToolId
CREATE INDEX IF NOT EXISTS "IX_QuoteLineItems_ToolId" ON "QuoteLineItems" ("ToolId");

-- Add to __EFMigrationsHistory if using EF Core migrations
-- INSERT INTO "__EFMigrationsHistory" ("MigrationId", "ProductVersion")
-- VALUES ('20250205_AddQuoteTables', '8.0.11');
