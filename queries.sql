-- name: monthly
-- Country-month rollup from the raw daily file (negative reporting corrections floored at zero)
SELECT continent, location AS country, strftime(date,'%Y-%m') AS month,
       sum(greatest(new_cases,0)) AS cases, sum(greatest(new_deaths,0)) AS deaths, max(population) AS population
FROM read_csv('{raw}', sample_size=-1) WHERE continent IS NOT NULL GROUP BY ALL;

-- name: country_report
-- Selected month vs prior month and same month last year, with per-million rates
WITH m AS (SELECT * FROM monthly_t)
SELECT c.continent, c.country, c.population, c.cases, c.deaths,
       p.cases AS cases_prior, p.deaths AS deaths_prior, y.deaths AS deaths_year_ago,
       round(1e6*c.deaths/c.population,2) AS deaths_per_m,
       CASE WHEN p.cases>=1000 THEN round(100.0*(c.cases-p.cases)/p.cases,0) END AS cases_mom_pct
FROM m c LEFT JOIN m p ON p.country=c.country AND p.month=strftime(CAST(c.month||'-01' AS DATE)-INTERVAL 1 MONTH,'%Y-%m')
         LEFT JOIN m y ON y.country=c.country AND y.month=strftime(CAST(c.month||'-01' AS DATE)-INTERVAL 1 YEAR,'%Y-%m')
WHERE c.month='{month}' AND c.population>0;

-- name: global_trend
SELECT month, sum(cases) AS cases, sum(deaths) AS deaths FROM monthly_t GROUP BY month ORDER BY month;

-- name: continent
SELECT continent, sum(cases) AS cases, sum(deaths) AS deaths, round(1e6*sum(deaths)/sum(population),1) AS deaths_per_m FROM report_t GROUP BY continent ORDER BY deaths DESC;
