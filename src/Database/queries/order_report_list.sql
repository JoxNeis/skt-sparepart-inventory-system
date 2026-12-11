-- =====================================================================
-- Query   : order_report_list
-- Type    : SELECT (one page)
-- Purpose : Active, not deleted (quantity > 0) orders of a plant with
--           an order date p_date_from .. p_date_to (whole days, both
--           inclusive) and how many days each took (REPORT ORDER):
--           day_difference = order date .. completion date, or
--           order date .. today while the order is not complete.
-- Filter  : p_filter_value is searched (contains, ignoring case) in
--           the column number p_filter_index (list below); 0 = every
--           column (search_text); blank value = no filter.
-- Paging  : keyset on (day_difference DESC, id). p_direction 'NEXT' =
--           rows after (p_key_number, p_key_id), 'PREV' = rows before
--           it; first page = 'NEXT' from (2147483647, 0). The DAO reads
--           the first page-size rows (NEXT) or the last ones (PREV).
--           Columns for p_filter_index:
--           1 uuid, 2 po_number, 3 sparepart (code - name),
--           4 quantity, 5 unit, 6 vendor (code - name), 7 order date,
--           8 completion date, 9 day difference, 10 status,
--           11 remarks, 12 person in charge.
--           Sorted by day_difference (largest first), then id.
--           Total rows: order_report_list_count.
-- =====================================================================
PARAMETERS
	[p_manufacturing_plant_id] Long,
	[p_date_from] DateTime,
	[p_date_to] DateTime,
	[p_filter_index] Long,
	[p_filter_value] Text(255),
	[p_direction] Text(4),
	[p_key_number] Long,
	[p_key_id] Long;
SELECT
	l.id AS id,
	l.uuid AS uuid,
	l.po_number AS po_number,
	l.order_date AS order_date,
	l.quantity AS quantity,
	l.ok_quantity_total AS ok_quantity_total,
	l.received_quantity_total AS received_quantity_total,
	l.remaining_quantity AS remaining_quantity,
	l.status AS [status],
	l.remarks AS remarks,
	l.system_remarks AS system_remarks,
	l.person_in_charge AS person_in_charge,
	l.activated_at AS activated_at,
	l.estimated_arrival AS estimated_arrival,
	l.completion_date AS completion_date,
	l.day_difference AS day_difference,
	l.sparepart_id AS sparepart_id,
	l.sparepart_code AS sparepart_code,
	l.sparepart_name AS sparepart_name,
	l.sparepart_unit_of_measurement AS sparepart_unit_of_measurement,
	l.vendor_id AS vendor_id,
	l.vendor_code AS vendor_code,
	l.vendor_name AS vendor_name,
	l.manufacturing_plant_name AS manufacturing_plant_name
FROM
	vw_order_list AS l
WHERE
	l.manufacturing_plant_id = [p_manufacturing_plant_id]
	AND l.order_date >= [p_date_from]
	AND l.order_date < DateAdd('d', 1, [p_date_to])
	AND l.quantity > 0
	AND (
		[p_filter_value] IS NULL
		OR InStr(1,
			IIf([p_filter_index] = 0,
				l.search_text,
				Choose([p_filter_index],
					l.uuid,
					l.po_number,
					l.sparepart_display,
					l.quantity_text,
					l.sparepart_unit_of_measurement,
					l.vendor_display,
					l.order_date_text,
					l.completion_date_text,
					l.day_difference_text,
					l.status,
					l.remarks,
					l.person_in_charge)),
			[p_filter_value]) > 0
	)
	AND IIf(
		[p_direction] = 'PREV',
		l.day_difference > [p_key_number]
			OR (l.day_difference = [p_key_number] AND l.id < [p_key_id]),
		l.day_difference < [p_key_number]
			OR (l.day_difference = [p_key_number] AND l.id > [p_key_id])
	)
ORDER BY
	l.day_difference DESC,
	l.id;
