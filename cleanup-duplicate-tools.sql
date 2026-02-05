-- One-time cleanup: Merge duplicate tools where a shorter kanban-style ToolCode
-- (e.g., P23172WP) exists alongside a longer master-style code (e.g., p23172wp3).
-- Keeps the shorter (kanban) tool and moves all FK references from the duplicate.
-- RUN THIS INSIDE pgAdmin on the cncjobshop database.
-- Back up the database before running.

DO $$
DECLARE
    rec RECORD;
    keeper_id INT;
    dup_id INT;
BEGIN
    FOR rec IN
        SELECT k."Id" AS keeper_id, k."ToolCode" AS keeper_code,
               d."Id" AS dup_id, d."ToolCode" AS dup_code
        FROM "Tools" k
        JOIN "Tools" d ON LOWER(d."ToolCode") LIKE LOWER(k."ToolCode") || '%'
                       AND d."Id" <> k."Id"
                       AND LENGTH(d."ToolCode") > LENGTH(k."ToolCode")
        ORDER BY k."ToolCode"
    LOOP
        keeper_id := rec.keeper_id;
        dup_id := rec.dup_id;

        RAISE NOTICE 'Merging "%" (id=%) into "%" (id=%)',
            rec.dup_code, dup_id, rec.keeper_code, keeper_id;

        -- ToolPriceBreaks: delete duplicate's (will be re-imported from master tool table)
        DELETE FROM "ToolPriceBreaks" WHERE "ToolId" = dup_id;

        -- ToolDocuments: delete duplicate's (will be re-synced)
        DELETE FROM "ToolDocuments" WHERE "ToolId" = dup_id;

        -- ReleaseLineItems: move if no UNIQUE(ReleaseId, ToolId) conflict.
        -- First, delete child Allocations and MilkRunItems for conflicting ReleaseLineItems
        -- (ones where the keeper already has a line item for the same release).
        DELETE FROM "Allocations" WHERE "ReleaseLineItemId" IN (
            SELECT dup_rli."Id"
            FROM "ReleaseLineItems" dup_rli
            WHERE dup_rli."ToolId" = dup_id
              AND EXISTS (
                  SELECT 1 FROM "ReleaseLineItems" keeper_rli
                  WHERE keeper_rli."ReleaseId" = dup_rli."ReleaseId"
                    AND keeper_rli."ToolId" = keeper_id
              )
        );
        DELETE FROM "MilkRunItems" WHERE "ReleaseLineItemId" IN (
            SELECT dup_rli."Id"
            FROM "ReleaseLineItems" dup_rli
            WHERE dup_rli."ToolId" = dup_id
              AND EXISTS (
                  SELECT 1 FROM "ReleaseLineItems" keeper_rli
                  WHERE keeper_rli."ReleaseId" = dup_rli."ReleaseId"
                    AND keeper_rli."ToolId" = keeper_id
              )
        );
        -- Delete conflicting ReleaseLineItems (keeper already has one for that release)
        DELETE FROM "ReleaseLineItems"
        WHERE "ToolId" = dup_id
          AND "ReleaseId" IN (
              SELECT "ReleaseId" FROM "ReleaseLineItems" WHERE "ToolId" = keeper_id
          );
        -- Move remaining (non-conflicting) ReleaseLineItems
        UPDATE "ReleaseLineItems" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- WorkOrders
        UPDATE "WorkOrders" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- InventoryLines
        UPDATE "InventoryLines" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- Allocations
        UPDATE "Allocations" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- MilkRunItems
        UPDATE "MilkRunItems" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- OutboundPurchaseOrderLines (also update the ToolCode string field)
        UPDATE "OutboundPurchaseOrderLines"
        SET "ToolId" = keeper_id, "ToolCode" = rec.keeper_code
        WHERE "ToolId" = dup_id;

        -- WOFlowEvents
        UPDATE "WOFlowEvents" SET "ToolId" = keeper_id WHERE "ToolId" = dup_id;

        -- WorkOrderStageLogs (via WorkOrder cascade, but just in case)
        -- No direct ToolId FK, handled via WorkOrder cascade.

        -- Delete the duplicate tool
        DELETE FROM "Tools" WHERE "Id" = dup_id;

        RAISE NOTICE 'Done merging "%" into "%"', rec.dup_code, rec.keeper_code;
    END LOOP;

    RAISE NOTICE 'Duplicate cleanup complete.';
END $$;
