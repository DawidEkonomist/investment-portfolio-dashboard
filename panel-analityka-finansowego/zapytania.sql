-- ===================================================================
-- Projekt Analityk Finansowy — analityczne zapytania SQL (SQLite)
-- Baza: analityk.db (tabele: klienci, finanse, inwestycje, decyzje, rekomendacje)
-- ===================================================================

-- --------------------------------------------------------------------
-- Ranking firm wg marży netto
-- Średni miesięczny przychód i zysk każdej firmy, marża i pozycja w rankingu
-- (CTE + funkcja okna RANK + JOIN klienci↔finanse).
-- --------------------------------------------------------------------
WITH agg AS (
    SELECT ID,
           AVG(Przychody) AS sr_przychod,
           AVG(Przychody - (KosztyStale+KosztyZmienne+Wynagrodzenia+Marketing)) AS sr_zysk
    FROM finanse
    GROUP BY ID
)
SELECT RANK() OVER (ORDER BY a.sr_zysk*1.0/a.sr_przychod DESC) AS pozycja,
       k.Nazwa, k.Branza, k.Kondycja,
       ROUND(a.sr_przychod)               AS przychod_mc,
       ROUND(a.sr_zysk)                   AS zysk_mc,
       ROUND(100.0*a.sr_zysk/a.sr_przychod, 1) AS marza_proc
FROM agg a
JOIN klienci k ON k.ID = a.ID
ORDER BY marza_proc DESC;


-- --------------------------------------------------------------------
-- Kohorty branżowe
-- Porównanie 10 branż: liczba firm, średni przychód, średnia marża,
-- ile firm w branży jest pod kreską (GROUP BY + agregaty + CASE).
-- --------------------------------------------------------------------
WITH agg AS (
    SELECT ID,
           AVG(Przychody) AS sr_p,
           AVG(Przychody - (KosztyStale+KosztyZmienne+Wynagrodzenia+Marketing)) AS sr_z
    FROM finanse
    GROUP BY ID
)
SELECT k.Branza,
       COUNT(*)                                  AS liczba_firm,
       ROUND(AVG(a.sr_p))                         AS sr_przychod_mc,
       ROUND(100.0*AVG(a.sr_z)/AVG(a.sr_p), 1)    AS sr_marza_proc,
       SUM(CASE WHEN a.sr_z < 0 THEN 1 ELSE 0 END) AS firm_na_minusie
FROM agg a
JOIN klienci k ON k.ID = a.ID
GROUP BY k.Branza
ORDER BY sr_marza_proc DESC;


-- --------------------------------------------------------------------
-- Liderzy i maruderzy wzrostu
-- Dynamika przychodów: średnia z pierwszych 6 mc vs ostatnich 6 mc i wzrost %
-- (funkcje okna ROW_NUMBER i COUNT OVER z PARTITION BY).
-- --------------------------------------------------------------------
WITH ponumerowane AS (
    SELECT ID, Przychody,
           ROW_NUMBER() OVER (PARTITION BY ID ORDER BY Okres) AS rn,
           COUNT(*)     OVER (PARTITION BY ID)                AS n
    FROM finanse
),
dynamika AS (
    SELECT ID,
           AVG(CASE WHEN rn <= 6     THEN Przychody END) AS start6,
           AVG(CASE WHEN rn >  n - 6 THEN Przychody END) AS koniec6
    FROM ponumerowane
    GROUP BY ID
)
SELECT k.Nazwa, k.Branza,
       ROUND(d.start6)                              AS start_6mc,
       ROUND(d.koniec6)                             AS ostatnie_6mc,
       ROUND(100.0*(d.koniec6 - d.start6)/d.start6, 1) AS wzrost_proc
FROM dynamika d
JOIN klienci k ON k.ID = d.ID
ORDER BY wzrost_proc DESC;


-- --------------------------------------------------------------------
-- Efektywność inwestycji wg firm
-- Liczba i suma inwestycji oraz średni oczekiwany ROI na firmę
-- (JOIN inwestycje↔klienci + GROUP BY).
-- --------------------------------------------------------------------
SELECT k.Nazwa, k.Branza,
       COUNT(i.ID)            AS liczba_inwestycji,
       SUM(i.Kwota)           AS suma_inwestycji,
       ROUND(AVG(i.OczekiwanyROI), 1) AS sr_roi_proc
FROM inwestycje i
JOIN klienci k ON k.ID = i.ID
GROUP BY i.ID
ORDER BY sr_roi_proc DESC;


-- --------------------------------------------------------------------
-- Lista ratunkowa — firmy pod presją
-- Firmy, które jednocześnie są pod kreską ORAZ kurczą się przychodowo
-- (łączenie wielu CTE + warunek na dwóch policzonych wskaźnikach).
-- --------------------------------------------------------------------
WITH agg AS (
    SELECT ID, AVG(Przychody) p,
           AVG(Przychody - (KosztyStale+KosztyZmienne+Wynagrodzenia+Marketing)) z
    FROM finanse GROUP BY ID
),
ponumerowane AS (
    SELECT ID, Przychody,
           ROW_NUMBER() OVER (PARTITION BY ID ORDER BY Okres) rn,
           COUNT(*)     OVER (PARTITION BY ID)                n
    FROM finanse
),
dynamika AS (
    SELECT ID,
           AVG(CASE WHEN rn <= 6 THEN Przychody END) s,
           AVG(CASE WHEN rn > n-6 THEN Przychody END) e
    FROM ponumerowane GROUP BY ID
)
SELECT k.Nazwa, k.Branza, k.Kondycja,
       ROUND(100.0*a.z/a.p, 1)              AS marza_proc,
       ROUND(100.0*(g.e-g.s)/g.s, 1)        AS wzrost_proc,
       ROUND(a.z)                           AS zysk_mc
FROM agg a
JOIN dynamika g ON g.ID = a.ID
JOIN klienci  k ON k.ID = a.ID
WHERE a.z < 0 AND (g.e - g.s) < 0
ORDER BY marza_proc ASC;


