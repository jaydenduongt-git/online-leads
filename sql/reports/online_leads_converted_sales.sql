WITH sales_by_month AS (
    SELECT
        m."customerCode",
        m."customerTypeValue",
        m."customerPriceList",
        m."customerCreatedDate",
        m."purchaseYearMonth" AS "yearMonth",

        -- AM/PM-aware order count (inclusive of month-end date)
        COUNT(DISTINCT CASE
            WHEN m.status = 1
             AND m."purchaseDate"::date >= m."purchaseMonthStartDate"
             AND m."purchaseDate"::date <= m."purchaseMonthEndDate"
            THEN m."purchaseDate"::date::text || '-' ||
                 CASE WHEN EXTRACT(HOUR FROM m."purchaseDate") < 12 THEN 'AM' ELSE 'PM' END
        END) AS "orderCount",

        MIN(CASE
            WHEN m.status = 1
             AND m."purchaseDate"::date >= m."purchaseMonthStartDate"
             AND m."purchaseDate"::date <= m."purchaseMonthEndDate"
            THEN m."purchaseDate"::date
        END) AS "minPurchaseDate",

        MAX(CASE
            WHEN m.status = 1
             AND m."purchaseDate"::date >= m."purchaseMonthStartDate"
             AND m."purchaseDate"::date <= m."purchaseMonthEndDate"
            THEN m."purchaseDate"::date
        END) AS "maxPurchaseDate",

        SUM(CASE
            WHEN m.status = 1
             AND m."purchaseDate"::date >= m."purchaseMonthStartDate"
             AND m."purchaseDate"::date <= m."purchaseMonthEndDate"
            THEN m."dedupedInvoiceTotalCal" ELSE 0::numeric
        END) AS "invoiceTotal",

        SUM(CASE
            WHEN m.status = 1
             AND m."purchaseDate"::date >= m."purchaseMonthStartDate"
             AND m."purchaseDate"::date <= m."purchaseMonthEndDate"
            THEN m."quantity" ELSE 0::numeric
        END) AS "invoiceQuantity"

    FROM {mv_schema}."mvSalesReturnsDetail" m
    WHERE m."purchaseDate" IS NOT NULL
      AND m."invoiceId" IS NOT NULL
      AND m.status = 1
    GROUP BY
        m."customerCode", m."customerTypeValue", m."customerPriceList",
        m."customerCreatedDate", m."purchaseYearMonth"
),

daily_period_counts AS (
    SELECT
        m."customerCode",
        m."purchaseDate"::date AS "day",
        CASE WHEN EXTRACT(HOUR FROM m."purchaseDate") < 12 THEN 'AM' ELSE 'PM' END AS "period",
        COUNT(DISTINCT m."invoiceId") AS "invoicesInPeriod"
    FROM {mv_schema}."mvSalesReturnsDetail" m
    WHERE m."purchaseDate" IS NOT NULL
      AND m."invoiceId" IS NOT NULL
      AND m.status = 1
    GROUP BY
        m."customerCode",
        m."purchaseDate"::date,
        CASE WHEN EXTRACT(HOUR FROM m."purchaseDate") < 12 THEN 'AM' ELSE 'PM' END
),

daily_am_pm AS (
    SELECT "customerCode", "day", COUNT(*) AS "distinctPeriods"
    FROM daily_period_counts
    GROUP BY "customerCode", "day"
),

customers_with_am_pm_split AS (
    SELECT DISTINCT "customerCode" FROM daily_am_pm WHERE "distinctPeriods" = 2
),

customers_with_dup_period AS (
    SELECT DISTINCT "customerCode" FROM daily_period_counts WHERE "invoicesInPeriod" >= 2
),

customer_master AS (
    SELECT DISTINCT ON ("customerCode")
        "customerCode",
        "customerPriceList",
        "purchaseDate"::date AS "purchaseDate",
        "customerName",
        "saleChannelName",
        "invoicePriceList"
    FROM {mv_schema}."mvSalesReturnsDetail"
    WHERE ("invoiceId" IS NOT NULL OR "returnId" IS NOT NULL)
    ORDER BY "customerCode", "purchaseDate" DESC, "invoiceId" DESC
),

returns_by_month AS (
    SELECT
        m."customerCode",
        m."customerTypeValue",
        m."customerPriceList",
        m."customerCreatedDate",
        m."returnYearMonth" AS "yearMonth",
        SUM(CASE
            WHEN m."returnStatus" = 1
             AND m."returnDate"::date >= m."returnMonthStartDate"
             AND m."returnDate"::date <= m."returnMonthEndDate"
            THEN COALESCE(m."returnTotal", 0::numeric) ELSE 0::numeric
        END) AS "returnTotal",
        SUM(CASE
            WHEN m."returnStatus" = 1
             AND m."returnDate"::date >= m."returnMonthStartDate"
             AND m."returnDate"::date <= m."returnMonthEndDate"
            THEN COALESCE(m."returnQuantity", 0::numeric) ELSE 0::numeric
        END) AS "returnQuantity"
    FROM {mv_schema}."mvSalesReturnsDetail" m
    WHERE m."returnDate" IS NOT NULL
    GROUP BY
        m."customerCode", m."customerTypeValue", m."customerPriceList",
        m."customerCreatedDate", m."returnYearMonth"
),

latest_leads_snapshot AS (
    SELECT COALESCE(%(snapshot_month)s::timestamp, MAX(snapshot_month)) AS target_snapshot_month
    FROM {leads_schema}."customerLeadsImport"
),

converted_online_leads AS (
    SELECT DISTINCT TRIM(l."mã_kh_ra_đơn") AS "customerCode"
    FROM {leads_schema}."customerLeadsImport" l
    CROSS JOIN latest_leads_snapshot ls
    WHERE l.snapshot_month = ls.target_snapshot_month
      AND TRIM(COALESCE(l."trạng_thái_hiện_tại", '')) LIKE '07%%'
      AND l."mã_kh_ra_đơn" IS NOT NULL
      AND TRIM(l."mã_kh_ra_đơn") <> ''
),

customer_summary AS (
    SELECT
        COALESCE(s."customerCode", r."customerCode")                        AS "customerCode",
        cm."customerName",
        cm."saleChannelName",
        s."minPurchaseDate",
        s."maxPurchaseDate",
        COALESCE(s."customerTypeValue", r."customerTypeValue")              AS "customerTypeValue",
        COALESCE(s."customerPriceList", r."customerPriceList")              AS "customerPriceList",
        cm."invoicePriceList",
        COALESCE(s."customerCreatedDate", r."customerCreatedDate")          AS "customerCreatedDate",
        COALESCE(s."yearMonth", r."yearMonth")                              AS "yearMonth",
        COALESCE(s."orderCount", 0)                                         AS "Tổng Số Đơn Hàng",
        COALESCE(s."invoiceTotal", 0) - COALESCE(r."returnTotal", 0)        AS "Tổng Doanh Số",
        COALESCE(s."invoiceQuantity", 0) - COALESCE(r."returnQuantity", 0)  AS "netQuantity",
        CASE WHEN wap."customerCode" IS NOT NULL THEN 'Có đơn AM và PM cùng ngày' ELSE NULL END AS "Ghi Chú AM/PM",
        CASE WHEN dup."customerCode" IS NOT NULL THEN 'Có nhiều đơn trong cùng buổi (AM hoặc PM)' ELSE NULL END AS "Ghi Chú Trùng Buổi"
    FROM sales_by_month s
    FULL OUTER JOIN returns_by_month r
        ON r."customerCode" = s."customerCode" AND r."yearMonth" = s."yearMonth"
    LEFT JOIN customer_master cm
        ON cm."customerCode" = COALESCE(s."customerCode", r."customerCode")
    LEFT JOIN customers_with_am_pm_split wap
        ON wap."customerCode" = COALESCE(s."customerCode", r."customerCode")
    LEFT JOIN customers_with_dup_period dup
        ON dup."customerCode" = COALESCE(s."customerCode", r."customerCode")
)

SELECT
    cs."customerCode"                               AS "Mã KH",
    cs."customerName"                               AS "Tên KH",
    cs."yearMonth"                                  AS "Tháng",
    TO_CHAR(cs."customerCreatedDate", 'DD/MM/YYYY') AS "Ngày Tạo Mã",
    TO_CHAR(cs."maxPurchaseDate", 'DD/MM/YYYY')     AS "Ngày giao dịch cuối",
    cs."Tổng Doanh Số",
    cs."Tổng Số Đơn Hàng"
FROM customer_summary cs
INNER JOIN converted_online_leads col
    ON col."customerCode" = cs."customerCode"
WHERE (%(year_month)s::text IS NULL OR cs."yearMonth" = %(year_month)s::text)
ORDER BY cs."Tổng Doanh Số" DESC;
