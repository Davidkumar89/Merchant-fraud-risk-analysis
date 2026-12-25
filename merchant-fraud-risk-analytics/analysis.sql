-- name: monthly
SELECT substr(txn_date,1,7) AS label,
       ROUND(10000.0*SUM(amount*is_fraud)/SUM(amount),1) AS value
FROM payments GROUP BY 1 ORDER BY 1;

-- name: segments
SELECT category || ', ' || channel AS label, ROUND(100.0*AVG(is_fraud),2) AS value
FROM payments GROUP BY category, channel ORDER BY value DESC, label LIMIT 8;

-- name: merchants
WITH m AS (
  SELECT merchant_id, category, SUM(is_fraud) AS cases,
         ROUND(SUM(amount*is_fraud),2) AS fraud_value
  FROM payments GROUP BY merchant_id, category
)
SELECT ROW_NUMBER() OVER (ORDER BY fraud_value DESC, merchant_id) AS rank, *
FROM m ORDER BY rank LIMIT 10;
