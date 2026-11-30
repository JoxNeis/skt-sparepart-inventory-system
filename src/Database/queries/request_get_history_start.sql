-- =====================================================================
-- Query   : request_get_history_start
-- Type    : SELECT (one row per plant)
-- Purpose : Where the request history of a plant starts, for the
--           FAST / SLOW / NON MOVING type of REKAP INVENTORY:
--             first_transaction_at  first document entered in the
--                                   application for the plant (any
--                                   state): the day the plant went
--                                   live
--             first_request_date    earliest active request (earlier
--                                   than go-live when old requests
--                                   were imported, backdated)
--           Both Null when the plant has no documents yet. The
--           service uses the earlier of the two.
-- =====================================================================
PARAMETERS
	[p_manufacturing_plant_id] Long;
SELECT
	(
		SELECT
			Min(t.created_at)
		FROM
			transactions AS t
		WHERE
			t.manufacturing_plant_id = [p_manufacturing_plant_id]
	) AS first_transaction_at,
	(
		SELECT
			Min(rq.request_date)
		FROM
			requests AS rq
				INNER JOIN vw_transaction_active AS ta
					ON ta.id = rq.transaction_id
		WHERE
			ta.manufacturing_plant_id = [p_manufacturing_plant_id]
			AND rq.quantity > 0
	) AS first_request_date
FROM
	manufacturing_plants AS mp
WHERE
	mp.id = [p_manufacturing_plant_id];
