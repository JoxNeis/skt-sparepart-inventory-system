-- =====================================================================
-- Query   : vw_order_progress
-- Type    : SELECT (view - no parameters, used by other queries)
-- Purpose : Active orders with what has been received so far, the
--           remaining quantity and the delivery status.
--             BELUM DATANG    nothing received yet
--             DATANG SEBAGIAN received, OK quantity < ordered
--             DATANG SEMUA    OK quantity >= ordered
--           completion_date = date of the last receive of an order
--           that is DATANG SEMUA (Null while it is not complete).
-- =====================================================================
SELECT
	o.id AS id,
	o.transaction_id AS transaction_id,
	t.uuid AS uuid,
	t.manufacturing_plant_id AS manufacturing_plant_id,
	t.activated_at AS activated_at,
	o.sparepart_id AS sparepart_id,
	o.vendor_id AS vendor_id,
	o.po_number AS po_number,
	o.order_date AS order_date,
	o.quantity AS quantity,
	o.remarks AS remarks,
	o.system_remarks AS system_remarks,
	o.person_in_charge AS person_in_charge,
	rt.ok_quantity_total AS ok_quantity_total,
	rt.received_quantity_total AS received_quantity_total,
	IIf(
		o.quantity - rt.ok_quantity_total < 0,
		0,
		o.quantity - rt.ok_quantity_total
	) AS remaining_quantity,
	IIf(
		rt.received_quantity_total = 0,
		'BELUM DATANG',
		IIf(
			rt.ok_quantity_total >= o.quantity,
			'DATANG SEMUA',
			'DATANG SEBAGIAN'
		)
	) AS status,
	IIf(
		rt.received_quantity_total > 0
			AND rt.ok_quantity_total >= o.quantity,
		rt.last_receive_date,
		Null
	) AS completion_date
FROM
	(orders AS o
		INNER JOIN vw_transaction_active AS t
			ON t.id = o.transaction_id)
		INNER JOIN vw_order_receive_total AS rt
			ON rt.order_id = o.id;
