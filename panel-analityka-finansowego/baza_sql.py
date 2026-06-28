"""
Dzień 3 — warstwa SQL.
Buduje bazę SQLite z 5 plików CSV, uruchamia analityczne zapytania
(rankingi, kohorty branżowe, liderzy wzrostu, lista ratunkowa) i eksportuje
wyniki do CSV dla arkusza "Rankingi". Dodatkowo zapisuje czytelny plik zapytania.sql.
"""
import sqlite3
import csv
from pathlib import Path

BASE = Path(__file__).parent
DANE = BASE / "dane"
WYNIKI = DANE / "wyniki"
WYNIKI.mkdir(exist_ok=True)
DB = BASE / "analityk.db"
if DB.exists():
    DB.unlink()

con = sqlite3.connect(DB)
cur = con.cursor()

# ---------------------------------------------------------------------------
# KROK 1: schemat + załadowanie danych
# ---------------------------------------------------------------------------
cur.executescript("""
CREATE TABLE klienci (
    ID TEXT PRIMARY KEY, Nazwa TEXT, Branza TEXT, Region TEXT,
    RokZalozenia INTEGER, Pracownicy INTEGER, Model TEXT, Kondycja TEXT
);
CREATE TABLE finanse (
    ID TEXT, Klucz TEXT, Rok INTEGER, Miesiac INTEGER, Okres TEXT,
    Przychody INTEGER, KosztyStale INTEGER, KosztyZmienne INTEGER,
    Wynagrodzenia INTEGER, Marketing INTEGER, Inwestycje INTEGER
);
CREATE TABLE inwestycje (ID TEXT, Kategoria TEXT, Kwota INTEGER, OczekiwanyROI REAL);
CREATE TABLE decyzje (ID TEXT, Data TEXT, Decyzja TEXT, Wplyw TEXT, EfektMiesieczny INTEGER);
CREATE TABLE rekomendacje (
    ID TEXT, Slot TEXT, Klucz TEXT, Obszar TEXT, Diagnoza TEXT,
    Akcja TEXT, Rekomendacja TEXT, Priorytet TEXT, Wplyw TEXT
);
""")

def wczytaj(tabela, plik, kolumny, typy):
    rows = []
    with open(DANE / plik, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            rows.append([t(r[k]) for k, t in zip(kolumny, typy)])
    cur.executemany(f"INSERT INTO {tabela} VALUES ({','.join('?'*len(kolumny))})", rows)
    return len(rows)

S, I, F = str, int, float
n_k = wczytaj("klienci", "klienci.csv",
              ["ID","Nazwa","Branza","Region","RokZalozenia","Pracownicy","Model","Kondycja"],
              [S,S,S,S,I,I,S,S])
n_f = wczytaj("finanse", "finanse.csv",
              ["ID","Klucz","Rok","Miesiac","Okres","Przychody","KosztyStale","KosztyZmienne","Wynagrodzenia","Marketing","Inwestycje"],
              [S,S,I,I,S,I,I,I,I,I,I])
n_i = wczytaj("inwestycje", "inwestycje.csv", ["ID","Kategoria","Kwota","OczekiwanyROI"], [S,S,I,F])
n_d = wczytaj("decyzje", "decyzje.csv", ["ID","Data","Decyzja","Wplyw","EfektMiesieczny"], [S,S,S,S,I])
n_r = wczytaj("rekomendacje", "rekomendacje.csv",
              ["ID","Slot","Klucz","Obszar","Diagnoza","Akcja","Rekomendacja","Priorytet","Wplyw"],
              [S,S,S,S,S,S,S,S,S])

cur.executescript("""
CREATE INDEX idx_fin_id ON finanse(ID);
CREATE INDEX idx_inw_id ON inwestycje(ID);
CREATE INDEX idx_dec_id ON decyzje(ID);
""")
con.commit()
print(f"[KROK 1] Baza zbudowana: klienci={n_k}, finanse={n_f}, inwestycje={n_i}, decyzje={n_d}, rekomendacje={n_r}")

# ---------------------------------------------------------------------------
# KROK 2: zapytania analityczne
# ---------------------------------------------------------------------------
Z = {}

Z["ranking_marza"] = ("Ranking firm wg marży netto",
"""Średni miesięczny przychód i zysk każdej firmy, marża i pozycja w rankingu
   (CTE + funkcja okna RANK + JOIN klienci↔finanse).""",
"""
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
""")

Z["kohorty_branze"] = ("Kohorty branżowe",
"""Porównanie 10 branż: liczba firm, średni przychód, średnia marża,
   ile firm w branży jest pod kreską (GROUP BY + agregaty + CASE).""",
"""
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
""")

Z["wzrost"] = ("Liderzy i maruderzy wzrostu",
"""Dynamika przychodów: średnia z pierwszych 6 mc vs ostatnich 6 mc i wzrost %
   (funkcje okna ROW_NUMBER i COUNT OVER z PARTITION BY).""",
"""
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
""")

Z["inwestycje_efekt"] = ("Efektywność inwestycji wg firm",
"""Liczba i suma inwestycji oraz średni oczekiwany ROI na firmę
   (JOIN inwestycje↔klienci + GROUP BY).""",
"""
SELECT k.Nazwa, k.Branza,
       COUNT(i.ID)            AS liczba_inwestycji,
       SUM(i.Kwota)           AS suma_inwestycji,
       ROUND(AVG(i.OczekiwanyROI), 1) AS sr_roi_proc
FROM inwestycje i
JOIN klienci k ON k.ID = i.ID
GROUP BY i.ID
ORDER BY sr_roi_proc DESC;
""")

Z["lista_ratunkowa"] = ("Lista ratunkowa — firmy pod presją",
"""Firmy, które jednocześnie są pod kreską ORAZ kurczą się przychodowo
   (łączenie wielu CTE + warunek na dwóch policzonych wskaźnikach).""",
"""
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
""")

# uruchom, pokaż podgląd, eksportuj
def run(sql):
    c = con.cursor(); c.execute(sql)
    cols = [d[0] for d in c.description]
    return cols, c.fetchall()

print("\n[KROK 2] Zapytania analityczne:")
for klucz, (tytul, opis, sql) in Z.items():
    cols, rows = run(sql)
    with open(WYNIKI / f"{klucz}.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(cols); w.writerows(rows)
    top = rows[0] if rows else []
    print(f"  • {tytul:38} → {len(rows):2} wierszy | przykład: {top}")

# ---------------------------------------------------------------------------
# KROK 3: zapisz czytelny plik zapytania.sql (artefakt do portfolio)
# ---------------------------------------------------------------------------
with open(BASE / "zapytania.sql", "w", encoding="utf-8") as f:
    f.write("-- ===================================================================\n")
    f.write("-- Projekt Analityk Finansowy — analityczne zapytania SQL (SQLite)\n")
    f.write("-- Baza: analityk.db (tabele: klienci, finanse, inwestycje, decyzje, rekomendacje)\n")
    f.write("-- ===================================================================\n\n")
    for klucz, (tytul, opis, sql) in Z.items():
        f.write(f"-- {'-'*68}\n-- {tytul}\n")
        for linia in opis.strip().split("\n"):
            f.write(f"-- {linia.strip()}\n")
        f.write(f"-- {'-'*68}\n{sql.strip()}\n\n\n")
print("\n[KROK 3] Zapisano: analityk.db oraz zapytania.sql")
con.close()
