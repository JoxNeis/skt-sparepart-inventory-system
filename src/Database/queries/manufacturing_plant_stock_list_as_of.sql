-- =====================================================================
-- Query   : manufacturing_plant_stock_list_as_of
-- Type    : SELECT (one page)
-- Purpose : REKAP INVENTORY on a chosen date: the rows of
--           manufacturing_plant_stock_list plus, for p_as_of_date,
--             stock_on_date          IN - OUT of every movement up to and
--                                    including p_as_of_date (stock card)
--             request_months         rolling months (of the last 12)
--                                    with at least one active request
--             covered_request_months the same, counting only the
--                                    first p_covered_months months
--                                    (months fully inside the data
--                                    history, see servicePlantStock)
--           Planning columns (ROP, safety stock, ...) are the current
--           values; they are not kept per date.
-- Months  : rolling, counted back from p_as_of_date. Month 0 is
--           (p_as_of_date - 1 month, p_as_of_date], month 1 the month
--           before it, ... month 11. For a request on day r:
--             m     = DateDiff('m', r, p_as_of_date)
--             month = m - 1 when r > DateAdd('m', -m, p_as_of_date),
--                     m     otherwise
-- Filter  : as manufacturing_plant_stock_list.
-- Paging  : as manufacturing_plant_stock_list (sparepart name, row id).
--           Total rows: manufacturing_plant_stock_count.
-- =====================================================================
PARAMETERS
	[p_manufacturing_plant_id] Long,
	[p_as_of_date] DateTime,
	[p_covered_months] Long,
	[p_filter_value] Text(255),
	[p_direction] Text(4),
	[p_key_text] Text(255),
	[p_key_id] Long;
SELECT
	ps.id AS id,
	ps.current_stock AS current_stock,
	IIf(b.balance IS NULL, 0, b.balance) AS stock_on_date,
	ps.reorder_point AS reorder_point,
	ps.safety_stock AS safety_stock,
	ps.lead_time_days AS lead_time_days,
	ps.average_daily_usage AS average_daily_usage,
	ps.daily_demand_std_dev AS daily_demand_std_dev,
	ps.service_level_z AS service_level_z,
	IIf(rm.request_months IS NULL, 0, rm.request_months) AS request_months,
	IIf(rm.covered_request_months IS NULL, 0, rm.covered_request_months) AS covered_request_months,
	s.id AS sparepart_id,
	s.code AS sparepart_code,
	s.[name] AS sparepart_name,
	s.unit_of_measurement AS sparepart_unit_of_measurement,
	s.alias AS sparepart_alias
FROM
	((manufacturing_plant_stocks AS ps
		INNER JOIN spareparts AS s
			ON s.id = ps.sparepart_id)
		LEFT JOIN (
			SELECT
				l.sparepart_id AS sparepart_id,
				Sum(l.quantity_in) - Sum(l.quantity_out) AS balance
			FROM
				vw_stock_ledger AS l
			WHERE
				l.manufacturing_plant_id = [p_manufacturing_plant_id]
				AND l.movement_date < DateAdd('d', 1, [p_as_of_date])
			GROUP BY
				l.sparepart_id
		) AS b
			ON b.sparepart_id = ps.sparepart_id)
		LEFT JOIN (
			SELECT
				x.sparepart_id AS sparepart_id,
				Count(*) AS request_months,
				Sum(IIf(x.month_index < [p_covered_months], 1, 0)) AS covered_request_months
			FROM (
				SELECT DISTINCT
					rq.sparepart_id AS sparepart_id,
					DateDiff('m', rq.request_date, [p_as_of_date])
					- IIf(
						rq.request_date > DateAdd('m', -DateDiff('m', rq.request_date, [p_as_of_date]), [p_as_of_date]),
						1,
						0
					) AS month_index
				FROM
					requests AS rq
						INNER JOIN vw_transaction_active AS t
							ON t.id = rq.transaction_id
				WHERE
					t.manufacturing_plant_id = [p_manufacturing_plant_id]
					AND rq.quantity > 0
					AND rq.request_date > DateAdd('m', -12, [p_as_of_date])
					AND rq.request_date < DateAdd('d', 1, [p_as_of_date])
			) AS x
			GROUP BY
				x.sparepart_id
		) AS rm
			ON rm.sparepart_id = ps.sparepart_id
WHERE
	ps.manufacturing_plant_id = [p_manufacturing_plant_id]
	AND s.deleted_at IS NULL
	AND (
		[p_filter_value] IS NULL
		OR InStr(1, s.code & ' - ' & s.[name] & '|' & s.alias, [p_filter_value]) > 0
	)
	AND IIf(
		[p_direction] = 'PREV',
		s.[name] < [p_key_text]
			OR (s.[name] = [p_key_text] AND ps.id < [p_key_id]),
		s.[name] > [p_key_text]
			OR (s.[name] = [p_key_text] AND ps.id > [p_key_id])
	)
ORDER BY
	s.[name],
	ps.id;
