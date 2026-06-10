-- ============================================================
-- Inventory On-Hand Stock Query — Dispatch Planner Agent
-- Source view: vw_getby_Onhand_dplanner
-- Returns current on-hand quantities per item per sub-inventory.
-- ============================================================
SELECT
    ORGANIZATION_NAME,
    ITEM_CODE,
    DESCRIPTION,
    SUBINVENTORY_CODE,
    ON_HAND
FROM
    vw_getby_Onhand_dplanner
ORDER BY
    ITEM_CODE
