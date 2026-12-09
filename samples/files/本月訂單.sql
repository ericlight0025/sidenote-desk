-- 虛構範例：查詢本月訂單
SELECT o.id, o.customer_name, o.amount
FROM orders o
WHERE o.created_at >= DATE '2026-12-01'
  AND o.status = 'PAID'
ORDER BY o.amount DESC;
