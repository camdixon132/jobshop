-- Populate PurchaseOrderTools from existing Tool.QbJobNumber relationships
-- This links tools to their QB Jobs with a default ordered quantity of 10

INSERT INTO "PurchaseOrderTools" ("PurchaseOrderId", "ToolId", "QuantityOrdered", "Notes", "CreatedDate")
SELECT DISTINCT
    po."Id" as "PurchaseOrderId",
    t."Id" as "ToolId",
    10 as "QuantityOrdered",  -- Default quantity, user will update
    NULL as "Notes",
    NOW() as "CreatedDate"
FROM "Tools" t
INNER JOIN "PurchaseOrders" po ON po."QbNumber" = t."QbJobNumber"
WHERE t."QbJobNumber" IS NOT NULL
  AND t."QbJobNumber" != ''
  AND t."IsActive" = true
  AND NOT EXISTS (
    -- Don't insert if already exists
    SELECT 1 FROM "PurchaseOrderTools" pot
    WHERE pot."PurchaseOrderId" = po."Id" AND pot."ToolId" = t."Id"
  );

-- Show what was inserted
SELECT
    po."QbNumber",
    COUNT(*) as "ToolCount"
FROM "PurchaseOrderTools" pot
INNER JOIN "PurchaseOrders" po ON po."Id" = pot."PurchaseOrderId"
GROUP BY po."QbNumber"
ORDER BY po."QbNumber";
