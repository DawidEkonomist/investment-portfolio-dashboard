"""
Projekt Analityk Finansowy — Dzień 1
Generator losowych, ale REALISTYCZNYCH danych klientów/firm.
Zapisuje dane do plików CSV (przydadzą się też w dniu SQL).
"""
import random
import csv
import math
from datetime import date
from pathlib import Path

random.seed(2026)  # powtarzalność — te same dane przy każdym uruchomieniu

OUT = Path(__file__).parent / "dane"
OUT.mkdir(exist_ok=True)

LICZBA_FIRM = 50
MIESIACE = [(2024 + (m // 12), (m % 12) + 1) for m in range(18)]  # 2024-01 .. 2025-06

# ---------------------------------------------------------------------------
# Profile branż: typowa struktura kosztów (udział w przychodach) i charakter
# ---------------------------------------------------------------------------
BRANZE = {
    "Gastronomia":        dict(przychod=(45_000, 220_000),  k_stale=0.22, k_zmienne=0.34, wynagrodzenia=0.28, marketing=0.05),
    "E-commerce":         dict(przychod=(60_000, 480_000),  k_stale=0.10, k_zmienne=0.45, wynagrodzenia=0.15, marketing=0.18),
    "IT / Software":      dict(przychod=(80_000, 600_000),  k_stale=0.08, k_zmienne=0.07, wynagrodzenia=0.55, marketing=0.08),
    "Produkcja":          dict(przychod=(120_000, 750_000), k_stale=0.25, k_zmienne=0.38, wynagrodzenia=0.20, marketing=0.04),
    "Usługi budowlane":   dict(przychod=(90_000, 520_000),  k_stale=0.12, k_zmienne=0.42, wynagrodzenia=0.30, marketing=0.03),
    "Handel detaliczny":  dict(przychod=(55_000, 380_000),  k_stale=0.18, k_zmienne=0.48, wynagrodzenia=0.16, marketing=0.06),
    "Logistyka":          dict(przychod=(100_000, 560_000), k_stale=0.15, k_zmienne=0.46, wynagrodzenia=0.22, marketing=0.03),
    "Agencja marketingowa": dict(przychod=(50_000, 300_000),k_stale=0.10, k_zmienne=0.12, wynagrodzenia=0.50, marketing=0.10),
    "Fitness / Zdrowie":  dict(przychod=(40_000, 200_000),  k_stale=0.30, k_zmienne=0.14, wynagrodzenia=0.30, marketing=0.10),
    "Edukacja online":    dict(przychod=(45_000, 260_000),  k_stale=0.08, k_zmienne=0.10, wynagrodzenia=0.45, marketing=0.20),
}

# Sezonowość: mnożnik przychodu wg miesiąca (1.0 = neutralnie)
SEZON = {
    "Gastronomia":       [0.85,0.85,0.95,1.0,1.1,1.2,1.3,1.3,1.05,0.95,0.9,1.15],
    "E-commerce":        [0.9,0.85,0.95,1.0,1.0,0.95,0.9,0.9,1.0,1.1,1.4,1.6],
    "Handel detaliczny": [0.85,0.85,0.95,1.0,1.05,1.0,0.95,0.95,1.05,1.1,1.35,1.6],
    "Fitness / Zdrowie": [1.4,1.3,1.15,1.05,1.0,0.95,0.85,0.8,1.05,1.0,0.95,0.9],
}
SEZON_NEUTRALNY = [1.0] * 12

ROOTS = ["Mistral","Bałtyk","Wisła","Tatra","Vega","Orion","Polmix","Greenline","Smart","Alfa",
         "Horyzont","Kontur","Nordis","Solaris","Kraft","Vento","Lumen","Pixel","Atlas","Forte",
         "Kameleon","Granit","Topaz","Bursztyn","Kaskada","Promień","Żuraw","Sokół","Delta","Nimbus",
         "Korab","Awangarda","Brzoza","Cedr","Drzewko","Echo","Fenix","Gepard","Helios","Iskra"]
SUF = ["Group","Trade","Solutions","Studio","Works","Systems","Partners","Logistic","Foods","Tech",
       "Polska","Express","Design","Market","Lab","Pro"]
FORMY = ["Sp. z o.o.", "S.A.", "Sp. z o.o.", "Sp. j.", "Sp. z o.o."]
REGIONY = ["Mazowieckie","Małopolskie","Śląskie","Wielkopolskie","Dolnośląskie","Pomorskie",
           "Łódzkie","Lubelskie","Zachodniopomorskie","Kujawsko-pomorskie","Podkarpackie"]

# Pula decyzji biznesowych: (treść, typowy wpływ, zakres efektu w zł/mc)
DECYZJE_POOL = [
    ("Zwiększenie budżetu marketingowego o 20%", "pozytywny", (8_000, 35_000)),
    ("Wprowadzenie nowej linii produktowej", "pozytywny", (10_000, 60_000)),
    ("Ekspansja na rynek zagraniczny", "pozytywny", (15_000, 90_000)),
    ("Wdrożenie systemu CRM", "pozytywny", (3_000, 18_000)),
    ("Renegocjacja umów z dostawcami", "pozytywny", (5_000, 25_000)),
    ("Podwyżka cen o 8%", "pozytywny", (6_000, 40_000)),
    ("Inwestycja w automatyzację", "pozytywny", (8_000, 45_000)),
    ("Zatrudnienie 3 nowych handlowców", "neutralny", (-15_000, 30_000)),
    ("Otwarcie nowego oddziału", "neutralny", (-40_000, 50_000)),
    ("Zmiana dostawcy logistyki", "neutralny", (-8_000, 15_000)),
    ("Redukcja zatrudnienia o 10%", "negatywny", (10_000, 30_000)),
    ("Wstrzymanie kampanii reklamowej", "negatywny", (-25_000, 5_000)),
    ("Opóźnienie wdrożenia produktu", "negatywny", (-30_000, -5_000)),
    ("Utrata kluczowego klienta", "negatywny", (-60_000, -15_000)),
    ("Wzrost kosztów najmu", "negatywny", (-20_000, -4_000)),
]

INWESTYCJE_KAT = ["Marketing i reklama","Technologia / IT","Sprzęt i maszyny","Zatrudnienie",
                  "Zapasy / magazyn","Badania i rozwój (R&D)","Nieruchomości","Szkolenia zespołu"]


def zaokr(x):
    return int(round(x, -2))  # zaokrąglenie do setek zł


def nazwa_firmy(uzyte):
    while True:
        n = f"{random.choice(ROOTS)} {random.choice(SUF)} {random.choice(FORMY)}"
        if n not in uzyte:
            uzyte.add(n)
            return n


# ---------------------------------------------------------------------------
# Generowanie
# ---------------------------------------------------------------------------
klienci, finanse, inwestycje, decyzje = [], [], [], []
uzyte_nazwy = set()

for i in range(1, LICZBA_FIRM + 1):
    kid = f"K{i:03d}"
    branza = random.choice(list(BRANZE.keys()))
    prof = BRANZE[branza]
    nazwa = nazwa_firmy(uzyte_nazwy)
    region = random.choice(REGIONY)
    rok_zal = random.randint(2008, 2023)
    pracownicy = random.randint(3, 220)
    model = random.choice(["B2B", "B2C", "B2B2C"])

    # Skala firmy zależna od liczby pracowników
    lo, hi = prof["przychod"]
    skala = 0.4 + (pracownicy / 220) * 1.3
    baza_przychod = random.uniform(lo, hi) * skala

    # Charakter: część firm rośnie, część stoi, część się zwija
    trend = random.choice([-0.03, -0.015, 0.0, 0.01, 0.02, 0.035, 0.05])

    # KONDYCJA FINANSOWA — kluczowe dla realizmu (kto na plusie, kto na minusie)
    kondycja = random.choices(
        ["Zagrożona", "Stabilna", "Rozwojowa"],
        weights=[22, 48, 30])[0]
    mnoznik_kosztow = {
        "Zagrożona": random.uniform(1.12, 1.32),   # przepala budżet -> strata
        "Stabilna":  random.uniform(0.96, 1.06),
        "Rozwojowa": random.uniform(0.80, 0.93),    # efektywna -> zdrowa marża
    }[kondycja]

    sezon = SEZON.get(branza, SEZON_NEUTRALNY)

    klienci.append(dict(
        ID=kid, Nazwa=nazwa, Branza=branza, Region=region,
        RokZalozenia=rok_zal, Pracownicy=pracownicy, Model=model,
        Kondycja=kondycja
    ))

    # --- Finanse miesięczne ---
    for idx, (rok, mc) in enumerate(MIESIACE):
        szum = random.uniform(0.88, 1.12)
        przychod = baza_przychod * ((1 + trend) ** idx) * sezon[mc - 1] * szum
        # koszty stałe i wynagrodzenia są "lepkie" (pegowane do bazy, nie do bieżącego przychodu)
        k_stale = baza_przychod * prof["k_stale"] * mnoznik_kosztow * random.uniform(0.95, 1.08)
        k_zmienne = przychod * prof["k_zmienne"] * mnoznik_kosztow * random.uniform(0.92, 1.08)
        wynagrodzenia = baza_przychod * prof["wynagrodzenia"] * mnoznik_kosztow * random.uniform(0.95, 1.05)
        marketing = przychod * prof["marketing"] * random.uniform(0.7, 1.3)
        inwest_mc = przychod * random.uniform(0.0, 0.06) if random.random() < 0.3 else 0

        finanse.append(dict(
            ID=kid,
            Klucz=f"{kid}|{rok}-{mc:02d}",
            Rok=rok, Miesiac=mc,
            Okres=f"{rok}-{mc:02d}",
            Przychody=zaokr(przychod),
            KosztyStale=zaokr(k_stale),
            KosztyZmienne=zaokr(k_zmienne),
            Wynagrodzenia=zaokr(wynagrodzenia),
            Marketing=zaokr(marketing),
            Inwestycje=zaokr(inwest_mc),
        ))

    # --- Inwestycje (gdzie idą pieniądze) ---
    n_inw = random.randint(3, 6)
    for kat in random.sample(INWESTYCJE_KAT, n_inw):
        kwota = zaokr(baza_przychod * random.uniform(0.05, 0.4))
        roi = round(random.uniform(-15, 60), 1)
        inwestycje.append(dict(ID=kid, Kategoria=kat, Kwota=kwota, OczekiwanyROI=roi))

    # --- Decyzje biznesowe ---
    n_dec = random.randint(4, 8)
    for _ in range(n_dec):
        tresc, wplyw, (elo, ehi) = random.choice(DECYZJE_POOL)
        rok, mc = random.choice(MIESIACE)
        decyzje.append(dict(
            ID=kid, Data=f"{rok}-{mc:02d}-{random.randint(1,28):02d}",
            Decyzja=tresc, Wplyw=wplyw, EfektMiesieczny=zaokr(random.uniform(elo, ehi))
        ))

# ---------------------------------------------------------------------------
# Zapis do CSV
# ---------------------------------------------------------------------------
def zapisz(nazwa, rows):
    p = OUT / nazwa
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    print(f"  {nazwa}: {len(rows)} wierszy")

print("Zapisuję dane:")
zapisz("klienci.csv", klienci)
zapisz("finanse.csv", finanse)
zapisz("inwestycje.csv", inwestycje)
zapisz("decyzje.csv", decyzje)
print(f"\nGotowe — {LICZBA_FIRM} firm, {len(MIESIACE)} miesięcy każda.")
