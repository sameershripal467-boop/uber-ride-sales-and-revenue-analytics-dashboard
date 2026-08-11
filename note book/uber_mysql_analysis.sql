/*
UBER RIDE ANALYSIS — MYSQL SQL SCRIPT
Dataset: uber.xlsx
Rows in supplied workbook: 150,000

IMPORTANT:
1. Import the Excel file into MySQL first.
2. Create a table named `uber_rides`.
3. Use the column names below.
4. If your import tool creates different names, adjust the SQL accordingly.
*/

CREATE DATABASE IF NOT EXISTS uber_analysis;
USE uber_analysis;

-- ============================================================
-- 1. TABLE STRUCTURE
-- ============================================================

DROP TABLE IF EXISTS uber_rides;

CREATE TABLE uber_rides (
    ride_date DATE,
    ride_time TIME,
    booking_id VARCHAR(30),
    booking_status VARCHAR(50),
    customer_id VARCHAR(30),
    vehicle_type VARCHAR(50),
    pickup_location VARCHAR(150),
    drop_location VARCHAR(150),
    cancelled_rides_by_customer INT NULL,
    reason_for_cancelling_by_customer VARCHAR(255) NULL,
    cancelled_rides_by_driver INT NULL,
    driver_cancellation_reason VARCHAR(255) NULL,
    incomplete_rides INT NULL,
    incomplete_rides_reason VARCHAR(255) NULL,
    booking_value DECIMAL(12,2) NULL,
    ride_distance DECIMAL(12,2) NULL,
    driver_ratings DECIMAL(4,2) NULL,
    customer_rating DECIMAL(4,2) NULL,
    payment_method VARCHAR(50) NULL
);

-- ============================================================
-- 2. BASIC DATA PROFILING
-- ============================================================

SELECT COUNT(*) AS total_rows
FROM uber_rides;

SELECT COUNT(DISTINCT booking_id) AS unique_bookings,
       COUNT(DISTINCT customer_id) AS unique_customers,
       COUNT(DISTINCT vehicle_type) AS vehicle_types,
       COUNT(DISTINCT pickup_location) AS pickup_locations,
       COUNT(DISTINCT drop_location) AS drop_locations
FROM uber_rides;

SELECT MIN(ride_date) AS min_date,
       MAX(ride_date) AS max_date
FROM uber_rides;

-- Duplicate booking IDs
SELECT booking_id, COUNT(*) AS row_count
FROM uber_rides
GROUP BY booking_id
HAVING COUNT(*) > 1
ORDER BY row_count DESC;

-- ============================================================
-- 3. NULL / DATA QUALITY CHECKS
-- ============================================================

SELECT
    SUM(ride_date IS NULL) AS null_date,
    SUM(ride_time IS NULL) AS null_time,
    SUM(booking_id IS NULL) AS null_booking_id,
    SUM(booking_status IS NULL) AS null_status,
    SUM(customer_id IS NULL) AS null_customer_id,
    SUM(vehicle_type IS NULL) AS null_vehicle_type,
    SUM(booking_value IS NULL) AS null_booking_value,
    SUM(ride_distance IS NULL) AS null_distance,
    SUM(driver_ratings IS NULL) AS null_driver_rating,
    SUM(customer_rating IS NULL) AS null_customer_rating,
    SUM(payment_method IS NULL) AS null_payment_method
FROM uber_rides;

-- ============================================================
-- 4. OVERALL KPI
-- ============================================================

SELECT
    COUNT(*) AS total_bookings,
    SUM(booking_status = 'Completed') AS completed_bookings,
    SUM(booking_status = 'Cancelled by Customer') AS customer_cancelled,
    SUM(booking_status = 'Cancelled by Driver') AS driver_cancelled,
    SUM(booking_status = 'No Driver Found') AS no_driver_found,
    SUM(booking_status = 'Incomplete') AS incomplete_rides,
    ROUND(
        SUM(booking_status = 'Completed') / COUNT(*) * 100, 2
    ) AS completion_rate_pct,
    ROUND(
        SUM(booking_status = 'Cancelled by Customer') / COUNT(*) * 100, 2
    ) AS customer_cancel_rate_pct,
    ROUND(
        SUM(booking_status = 'Cancelled by Driver') / COUNT(*) * 100, 2
    ) AS driver_cancel_rate_pct,
    ROUND(
        SUM(booking_status = 'No Driver Found') / COUNT(*) * 100, 2
    ) AS no_driver_rate_pct,
    ROUND(
        SUM(booking_status = 'Incomplete') / COUNT(*) * 100, 2
    ) AS incomplete_rate_pct,
    ROUND(SUM(
        CASE WHEN booking_status = 'Completed'
             THEN booking_value ELSE 0 END
    ), 2) AS total_completed_revenue,
    ROUND(AVG(ride_distance), 2) AS avg_ride_distance,
    ROUND(SUM(ride_distance), 2) AS total_ride_distance
FROM uber_rides;

-- ============================================================
-- 5. BOOKING STATUS ANALYSIS
-- ============================================================

SELECT
    booking_status,
    COUNT(*) AS bookings,
    ROUND(COUNT(*) / (SELECT COUNT(*) FROM uber_rides) * 100, 2)
        AS booking_share_pct,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(booking_value), 2) AS avg_booking_value,
    ROUND(AVG(ride_distance), 2) AS avg_distance
FROM uber_rides
GROUP BY booking_status
ORDER BY bookings DESC;

-- ============================================================
-- 6. VEHICLE ANALYSIS
-- ============================================================

SELECT
    vehicle_type,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(booking_value), 2) AS avg_booking_value,
    ROUND(SUM(ride_distance), 2) AS total_distance,
    ROUND(AVG(ride_distance), 2) AS avg_distance,
    ROUND(AVG(driver_ratings), 2) AS avg_driver_rating,
    ROUND(AVG(customer_rating), 2) AS avg_customer_rating,
    ROUND(COUNT(*) / (SELECT COUNT(*) FROM uber_rides) * 100, 2)
        AS booking_share_pct
FROM uber_rides
GROUP BY vehicle_type
ORDER BY bookings DESC;

-- Vehicle revenue ranking
SELECT
    vehicle_type,
    ROUND(SUM(booking_value), 2) AS revenue,
    DENSE_RANK() OVER (ORDER BY SUM(booking_value) DESC) AS revenue_rank
FROM uber_rides
GROUP BY vehicle_type
ORDER BY revenue_rank;

-- ============================================================
-- 7. PAYMENT METHOD ANALYSIS
-- ============================================================

SELECT
    payment_method,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(booking_value), 2) AS avg_booking_value,
    ROUND(
        SUM(booking_value) /
        NULLIF((SELECT SUM(booking_value) FROM uber_rides), 0) * 100,
        2
    ) AS revenue_share_pct
FROM uber_rides
GROUP BY payment_method
ORDER BY revenue DESC;

-- ============================================================
-- 8. MONTHLY ANALYSIS
-- ============================================================

SELECT
    YEAR(ride_date) AS year,
    MONTH(ride_date) AS month_number,
    DATE_FORMAT(ride_date, '%M') AS month_name,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(SUM(ride_distance), 2) AS distance
FROM uber_rides
GROUP BY YEAR(ride_date), MONTH(ride_date)
ORDER BY year, month_number;

-- ============================================================
-- 9. DAY-OF-WEEK ANALYSIS
-- ============================================================

SELECT
    DAYNAME(ride_date) AS day_name,
    DAYOFWEEK(ride_date) AS day_number,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue
FROM uber_rides
GROUP BY DAYNAME(ride_date), DAYOFWEEK(ride_date)
ORDER BY day_number;

-- ============================================================
-- 10. HOURLY DEMAND
-- ============================================================

SELECT
    HOUR(ride_time) AS hour,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue
FROM uber_rides
GROUP BY HOUR(ride_time)
ORDER BY hour;

-- ============================================================
-- 11. TOP PICKUP LOCATIONS
-- ============================================================

SELECT
    pickup_location,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(ride_distance), 2) AS avg_distance
FROM uber_rides
GROUP BY pickup_location
ORDER BY bookings DESC
LIMIT 20;

-- ============================================================
-- 12. TOP DROP LOCATIONS
-- ============================================================

SELECT
    drop_location,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(ride_distance), 2) AS avg_distance
FROM uber_rides
GROUP BY drop_location
ORDER BY bookings DESC
LIMIT 20;

-- ============================================================
-- 13. TOP ROUTES
-- ============================================================

SELECT
    pickup_location,
    drop_location,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(ride_distance), 2) AS avg_distance
FROM uber_rides
GROUP BY pickup_location, drop_location
ORDER BY bookings DESC
LIMIT 50;

-- ============================================================
-- 14. CUSTOMER CANCELLATION REASONS
-- ============================================================

SELECT
    reason_for_cancelling_by_customer AS cancellation_reason,
    COUNT(*) AS cancellations
FROM uber_rides
WHERE booking_status = 'Cancelled by Customer'
GROUP BY reason_for_cancelling_by_customer
ORDER BY cancellations DESC;

-- ============================================================
-- 15. DRIVER CANCELLATION REASONS
-- ============================================================

SELECT
    driver_cancellation_reason,
    COUNT(*) AS cancellations
FROM uber_rides
WHERE booking_status = 'Cancelled by Driver'
GROUP BY driver_cancellation_reason
ORDER BY cancellations DESC;

-- ============================================================
-- 16. INCOMPLETE RIDE REASONS
-- ============================================================

SELECT
    incomplete_rides_reason,
    COUNT(*) AS incomplete_bookings
FROM uber_rides
WHERE booking_status = 'Incomplete'
GROUP BY incomplete_rides_reason
ORDER BY incomplete_bookings DESC;

-- ============================================================
-- 17. RATING ANALYSIS
-- ============================================================

SELECT
    vehicle_type,
    ROUND(AVG(driver_ratings), 2) AS avg_driver_rating,
    ROUND(AVG(customer_rating), 2) AS avg_customer_rating,
    COUNT(*) AS bookings
FROM uber_rides
GROUP BY vehicle_type
ORDER BY avg_customer_rating DESC;

-- ============================================================
-- 18. REVENUE EFFICIENCY
-- ============================================================

SELECT
    ROUND(
        SUM(CASE WHEN booking_status = 'Completed'
                 THEN booking_value ELSE 0 END)
        / NULLIF(SUM(CASE WHEN booking_status = 'Completed'
                          THEN 1 ELSE 0 END), 0),
        2
    ) AS revenue_per_completed_booking,
    ROUND(
        SUM(CASE WHEN booking_status = 'Completed'
                 THEN booking_value ELSE 0 END)
        / NULLIF(SUM(CASE WHEN booking_status = 'Completed'
                          THEN ride_distance ELSE 0 END), 0),
        2
    ) AS revenue_per_distance
FROM uber_rides;

-- ============================================================
-- 19. VEHICLE × BOOKING STATUS
-- ============================================================

SELECT
    vehicle_type,
    booking_status,
    COUNT(*) AS bookings,
    ROUND(SUM(booking_value), 2) AS revenue
FROM uber_rides
GROUP BY vehicle_type, booking_status
ORDER BY vehicle_type, bookings DESC;

-- ============================================================
-- 20. LOCATION × CANCELLATION
-- ============================================================

SELECT
    pickup_location,
    COUNT(*) AS total_bookings,
    SUM(booking_status = 'Cancelled by Customer') AS customer_cancelled,
    SUM(booking_status = 'Cancelled by Driver') AS driver_cancelled,
    SUM(booking_status = 'No Driver Found') AS no_driver_found,
    ROUND(
        SUM(booking_status IN
            ('Cancelled by Customer','Cancelled by Driver','No Driver Found'))
        / COUNT(*) * 100,
        2
    ) AS loss_rate_pct
FROM uber_rides
GROUP BY pickup_location
HAVING COUNT(*) >= 50
ORDER BY loss_rate_pct DESC;

-- ============================================================
-- 21. CUSTOMER-LEVEL ANALYSIS
-- ============================================================

SELECT
    customer_id,
    COUNT(*) AS total_bookings,
    SUM(booking_status = 'Completed') AS completed_bookings,
    ROUND(SUM(booking_value), 2) AS total_booking_value,
    ROUND(AVG(booking_value), 2) AS avg_booking_value,
    ROUND(AVG(customer_rating), 2) AS avg_customer_rating
FROM uber_rides
GROUP BY customer_id
ORDER BY total_booking_value DESC
LIMIT 100;

-- ============================================================
-- 22. HIGH-VALUE COMPLETED RIDES
-- ============================================================

SELECT
    booking_id,
    customer_id,
    vehicle_type,
    pickup_location,
    drop_location,
    booking_value,
    ride_distance,
    payment_method
FROM uber_rides
WHERE booking_status = 'Completed'
ORDER BY booking_value DESC
LIMIT 50;

-- ============================================================
-- 23. DATA QUALITY / BUSINESS CHECKS
-- ============================================================

-- Negative values
SELECT *
FROM uber_rides
WHERE booking_value < 0
   OR ride_distance < 0;

-- Invalid ratings
SELECT *
FROM uber_rides
WHERE driver_ratings NOT BETWEEN 1 AND 5
   OR customer_rating NOT BETWEEN 1 AND 5;

-- Completed rides without booking value
SELECT COUNT(*) AS completed_without_value
FROM uber_rides
WHERE booking_status = 'Completed'
  AND booking_value IS NULL;

-- Completed rides without distance
SELECT COUNT(*) AS completed_without_distance
FROM uber_rides
WHERE booking_status = 'Completed'
  AND ride_distance IS NULL;

-- ============================================================
-- 24. CREATE ANALYTICAL VIEW FOR POWER BI
-- ============================================================

CREATE OR REPLACE VIEW vw_uber_daily_analysis AS
SELECT
    ride_date,
    COUNT(*) AS total_bookings,
    SUM(booking_status = 'Completed') AS completed_bookings,
    SUM(booking_status = 'Cancelled by Customer') AS customer_cancelled,
    SUM(booking_status = 'Cancelled by Driver') AS driver_cancelled,
    SUM(booking_status = 'No Driver Found') AS no_driver_found,
    SUM(booking_status = 'Incomplete') AS incomplete_bookings,
    ROUND(SUM(
        CASE WHEN booking_status = 'Completed'
             THEN booking_value ELSE 0 END
    ), 2) AS completed_revenue,
    ROUND(SUM(ride_distance), 2) AS total_distance,
    ROUND(AVG(ride_distance), 2) AS avg_distance
FROM uber_rides
GROUP BY ride_date
ORDER BY ride_date;

-- ============================================================
-- 25. CREATE VEHICLE SUMMARY VIEW
-- ============================================================

CREATE OR REPLACE VIEW vw_uber_vehicle_summary AS
SELECT
    vehicle_type,
    COUNT(*) AS bookings,
    SUM(booking_status = 'Completed') AS completed_bookings,
    SUM(booking_status IN
        ('Cancelled by Customer','Cancelled by Driver','No Driver Found'))
        AS lost_bookings,
    ROUND(SUM(booking_value), 2) AS revenue,
    ROUND(AVG(booking_value), 2) AS avg_booking_value,
    ROUND(AVG(ride_distance), 2) AS avg_distance,
    ROUND(AVG(driver_ratings), 2) AS avg_driver_rating,
    ROUND(AVG(customer_rating), 2) AS avg_customer_rating
FROM uber_rides
GROUP BY vehicle_type;

-- ============================================================
-- END OF SCRIPT
-- ============================================================
