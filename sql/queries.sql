-- SIMULATED DATA. Results describe patterns in this sample and do not show causes.
-- Each query starts with a "-- @name:" line, which run_queries.py uses as its heading.
-- NPS = % promoters - % detractors. Multiply by 100.0 (not 100) to avoid integer division.

-- @name: Q1a. NPS and 95% margin of error per platform
-- With p = promoter share and d = detractor share:
-- margin (points) = 1.96 * 100 * SQRT((p + d - (p - d)^2) / n)
WITH shares AS (
    SELECT platform,
           COUNT(*) AS n,
           AVG(nps_category = 'Promoter')  AS p,
           AVG(nps_category = 'Detractor') AS d
    FROM survey_responses
    GROUP BY platform
)
SELECT platform,
       n,
       ROUND(100.0 * (p - d), 1) AS nps,
       ROUND(196.0 * SQRT((p + d - (p - d) * (p - d)) / n), 1) AS margin_95
FROM shares
ORDER BY nps DESC;

-- @name: Q1b. NPS by segment (all platforms together)
-- UNION ALL stacks one block per segment type. Small groups are less reliable, so check n.
WITH segments AS (
    SELECT 'City tier' AS segment, city_tier AS value, nps_category FROM survey_responses
    UNION ALL
    SELECT 'Age group', age_group, nps_category FROM survey_responses
    UNION ALL
    SELECT 'Usage band', usage_band, nps_category FROM survey_responses
    UNION ALL
    SELECT 'Tenure band', tenure_band, nps_category FROM survey_responses
    UNION ALL
    SELECT 'Price sensitivity', price_sensitivity, nps_category FROM survey_responses
)
SELECT segment,
       value,
       COUNT(*) AS n,
       ROUND(100.0 * (SUM(nps_category = 'Promoter') - SUM(nps_category = 'Detractor')) / COUNT(*), 1) AS nps
FROM segments
GROUP BY segment, value
ORDER BY segment, value;

-- @name: Q1c. Promoter, passive and detractor counts per platform
-- The counts behind the NPS figures in Q1a.
SELECT platform,
       SUM(nps_category = 'Promoter')  AS promoters,
       SUM(nps_category = 'Passive')   AS passives,
       SUM(nps_category = 'Detractor') AS detractors,
       COUNT(*) AS n
FROM survey_responses
GROUP BY platform
ORDER BY platform;

-- @name: Q2a. Average rating per platform and touchpoint
SELECT s.platform,
       j.touchpoint,
       COUNT(j.rating) AS n,
       ROUND(AVG(j.rating), 2) AS avg_rating
FROM journey_ratings AS j
JOIN survey_responses AS s ON s.respondent_id = j.respondent_id
GROUP BY s.platform, j.touchpoint
ORDER BY s.platform, MIN(j.touchpoint_id);

-- @name: Q2b. Promoter minus detractor rating gap per touchpoint
-- CASE returns NULL for other categories, and AVG ignores NULL.
SELECT j.touchpoint,
       ROUND(AVG(CASE WHEN s.nps_category = 'Promoter'  THEN j.rating END), 2) AS promoter_avg,
       ROUND(AVG(CASE WHEN s.nps_category = 'Detractor' THEN j.rating END), 2) AS detractor_avg,
       ROUND(AVG(CASE WHEN s.nps_category = 'Promoter'  THEN j.rating END)
           - AVG(CASE WHEN s.nps_category = 'Detractor' THEN j.rating END), 2) AS pd_gap
FROM journey_ratings AS j
JOIN survey_responses AS s ON s.respondent_id = j.respondent_id
GROUP BY j.touchpoint
ORDER BY pd_gap DESC;

-- @name: Q2c. Complaint and praise themes by NPS category
-- Counts respondents (not sentences), so one person repeating a theme counts once.
SELECT f.tone,
       f.theme,
       COUNT(DISTINCT CASE WHEN s.nps_category = 'Promoter'  THEN s.respondent_id END) AS promoters,
       COUNT(DISTINCT CASE WHEN s.nps_category = 'Passive'   THEN s.respondent_id END) AS passives,
       COUNT(DISTINCT CASE WHEN s.nps_category = 'Detractor' THEN s.respondent_id END) AS detractors,
       COUNT(DISTINCT s.respondent_id) AS all_respondents
FROM feedback_themes AS f
JOIN survey_responses AS s ON s.respondent_id = f.respondent_id
WHERE f.tone IN ('Complaint', 'Praise')
GROUP BY f.tone, f.theme
ORDER BY f.tone, all_respondents DESC, f.theme;

-- @name: Q3. Priority label per platform and touchpoint
-- Matters a lot: the touchpoint's P-D gap is >= the median of the 7 gaps.
-- Weak: the platform's average is below the all-respondent average for that touchpoint.
-- Comparisons use unrounded values. SQLite has no MEDIAN, so take the 4th of 7 sorted gaps.
WITH touchpoint_stats AS (
    SELECT j.touchpoint,
           MIN(j.touchpoint_id) AS touchpoint_id,
           AVG(j.rating) AS overall_avg,
           AVG(CASE WHEN s.nps_category = 'Promoter'  THEN j.rating END)
         - AVG(CASE WHEN s.nps_category = 'Detractor' THEN j.rating END) AS pd_gap
    FROM journey_ratings AS j
    JOIN survey_responses AS s ON s.respondent_id = j.respondent_id
    GROUP BY j.touchpoint
),
median_gap AS (
    SELECT pd_gap AS median_value
    FROM touchpoint_stats
    ORDER BY pd_gap
    LIMIT 1 OFFSET 3
),
platform_stats AS (
    SELECT s.platform, j.touchpoint, AVG(j.rating) AS platform_avg
    FROM journey_ratings AS j
    JOIN survey_responses AS s ON s.respondent_id = j.respondent_id
    GROUP BY s.platform, j.touchpoint
)
SELECT p.platform,
       p.touchpoint,
       ROUND(p.platform_avg, 2) AS platform_avg,
       ROUND(t.overall_avg, 2)  AS overall_avg,
       ROUND(t.pd_gap, 3)       AS pd_gap,
       ROUND(m.median_value, 3) AS median_gap,
       CASE
           WHEN t.pd_gap >= m.median_value AND p.platform_avg < t.overall_avg THEN 'FIX FIRST'
           WHEN t.pd_gap >= m.median_value THEN 'PROTECT'
           WHEN p.platform_avg < t.overall_avg THEN 'Fix later'
           ELSE 'Maintain'
       END AS priority
FROM platform_stats AS p
JOIN touchpoint_stats AS t ON t.touchpoint = p.touchpoint
CROSS JOIN median_gap AS m
ORDER BY p.platform, t.touchpoint_id;

-- @name: Q3b. Complaints by platform and theme (context for the priority labels)
-- Number of respondents with at least one complaint sentence on the theme.
SELECT s.platform,
       f.theme,
       COUNT(DISTINCT f.respondent_id) AS respondents_complaining
FROM feedback_themes AS f
JOIN survey_responses AS s ON s.respondent_id = f.respondent_id
WHERE f.tone = 'Complaint'
GROUP BY s.platform, f.theme
ORDER BY s.platform, respondents_complaining DESC, f.theme;
