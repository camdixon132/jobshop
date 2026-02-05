-- Migrate ToolDocuments.FilePath from absolute paths to relative paths.
-- Strips everything up to and including "ToolDocuments\" or "ToolDocuments/"
-- so that "C:\...\ToolDocuments\ABC-123\blueprint.pdf" becomes "ABC-123\blueprint.pdf"
-- This is a data-only migration — no schema changes needed.

-- Handle backslash paths (Windows-style)
UPDATE "ToolDocuments"
SET "FilePath" = SUBSTRING("FilePath" FROM POSITION('ToolDocuments\' IN "FilePath") + LENGTH('ToolDocuments\'))
WHERE "FilePath" LIKE '%ToolDocuments\%'
  AND "FilePath" NOT LIKE 'ToolDocuments\%';

-- Handle forward-slash paths
UPDATE "ToolDocuments"
SET "FilePath" = SUBSTRING("FilePath" FROM POSITION('ToolDocuments/' IN "FilePath") + LENGTH('ToolDocuments/'))
WHERE "FilePath" LIKE '%ToolDocuments/%'
  AND "FilePath" NOT LIKE 'ToolDocuments/%';
