-- ============================================================
-- Orders Query — Dispatch Planner Agent
-- Source view: vw_getby_orders_dplanner
-- Parameters (passed as bind variables from Python):
--   :p_start_date  — order start date  (DATE RANGE mode)
--   :p_end_date    — order end date    (DATE RANGE mode)
-- For ORDER NUMBER mode, Python injects order numbers directly.
-- ============================================================
SELECT
    ORDER_NUMBER,
    ORDERED_DATE,
    ACCOUNT_NUMBER,
    ACCOUNT_NAME,
    ITEM_CODE,
    DESCRIPTION,
    CRV_TYPE,
    LINE_TYPE,
    ORDER_QTY
FROM
    vw_getby_orders_dplanner
WHERE
    1 = 1
    AND ORDERED_DATE BETWEEN :p_start_date AND :p_end_date
ORDER BY
    ORDERED_DATE, ORDER_NUMBER
