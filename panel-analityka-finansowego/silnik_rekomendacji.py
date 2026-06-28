"""
Silnik rekomendacji — "mózg analityka finansowego".
Czyta dane finansowe + inwestycje + decyzje, liczy wskaźniki per firma
i generuje konkretne rekomendacje (Dodać / Odjąć / Zmienić / Utrzymać) po polsku.
Styl: mix — twarda diagnoza liczbowa + narracja doradcy.
"""
import csv
from pathlib import Path
from statistics import mean, pstdev
from collections import defaultdict

OUT = Path(__file__).parent / "dane"


def pl(x, dec=1):
    return f"{x:,.{dec}f}".replace(",", " ").replace(".", ",")


def pct(x):
    return f"{x*100:.1f}".replace(".", ",") + "%"


def load(name):
    with open(OUT / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


klienci = load("klienci.csv")
finanse = load("finanse.csv")
inwest  = load("inwestycje.csv")
decyzje = load("decyzje.csv")

fin_by_id = defaultdict(list)
for r in finanse:
    fin_by_id[r["ID"]].append(r)

inv_by_id = defaultdict(list)
for r in inwest:
    inv_by_id[r["ID"]].append(r)

dec_by_id = defaultdict(list)
for r in decyzje:
    dec_by_id[r["ID"]].append(r)

emp_by_id = {k["ID"]: int(k["Pracownicy"]) for k in klienci}


def agreguj(kid):
    rows = sorted(fin_by_id[kid], key=lambda r: r["Okres"])
    rev = [float(r["Przychody"]) for r in rows]
    fix = [float(r["KosztyStale"]) for r in rows]
    var = [float(r["KosztyZmienne"]) for r in rows]
    sal = [float(r["Wynagrodzenia"]) for r in rows]
    mkt = [float(r["Marketing"]) for r in rows]
    a_rev, a_fix, a_var, a_sal, a_mkt = map(mean, (rev, fix, var, sal, mkt))
    a_cost = a_fix + a_var + a_sal + a_mkt
    a_profit = a_rev - a_cost
    margin = a_profit / a_rev if a_rev else 0
    first6, last6 = mean(rev[:6]), mean(rev[-6:])
    growth = (last6 - first6) / first6 if first6 else 0
    # dyscyplina kosztowa: tempo wzrostu kosztów vs przychodów
    cost = [fix[i] + var[i] + sal[i] + mkt[i] for i in range(len(rev))]
    c_first6, c_last6 = mean(cost[:6]), mean(cost[-6:])
    cost_growth = (c_last6 - c_first6) / c_first6 if c_first6 else 0
    # zmienność przychodów (współczynnik zmienności)
    rev_cv = pstdev(rev) / a_rev if a_rev else 0
    # inwestycje
    inv = inv_by_id.get(kid, [])
    inv_sum = sum(float(x["Kwota"]) for x in inv)
    inv_roi = mean([float(x["OczekiwanyROI"]) for x in inv]) if inv else 0
    inv_cnt = len(inv)
    # decyzje
    dec = dec_by_id.get(kid, [])
    dec_eff = sum(float(x["EfektMiesieczny"]) for x in dec)
    dec_neg = sum(1 for x in dec if float(x["EfektMiesieczny"]) < 0)
    dec_cnt = len(dec)
    return dict(
        rev=a_rev, fix=a_fix, var=a_var, sal=a_sal, mkt=a_mkt,
        cost=a_cost, profit=a_profit, margin=margin, growth=growth,
        cost_growth=cost_growth, rev_cv=rev_cv,
        fix_s=a_fix / a_rev, var_s=a_var / a_rev, sal_s=a_sal / a_rev, mkt_s=a_mkt / a_rev,
        inv_sum=inv_sum, inv_roi=inv_roi, inv_cnt=inv_cnt,
        dec_eff=dec_eff, dec_neg=dec_neg, dec_cnt=dec_cnt,
    )


def rekomendacje(kid):
    m = agreguj(kid)
    recs = []  # (priorytet_num, dict)

    # 1. Rentowność ujemna — najwyższy priorytet
    if m["margin"] < 0:
        recs.append((3, dict(
            Obszar="Rentowność",
            Diagnoza=f"Firma działa na minusie — średnia miesięczna strata to {pl(abs(m['profit']),0)} zł, marża netto {pct(m['margin'])}.",
            Akcja="ODJĄĆ",
            Rekomendacja="Pilny przegląd struktury kosztów i korekta cennika. Zacznij od największej pozycji kosztowej, by w 2–3 miesiące wyjść powyżej progu rentowności.",
            Priorytet="Wysoki",
            Wplyw=f"Wyjście na plus: +{pl(abs(m['profit']),0)} zł/mc")))
    elif m["margin"] < 0.05:
        recs.append((2, dict(
            Obszar="Rentowność",
            Diagnoza=f"Bardzo niska marża netto ({pct(m['margin'])}) — firma jest na granicy opłacalności, każdy słabszy miesiąc spycha ją pod kreskę.",
            Akcja="ZMIENIĆ",
            Rekomendacja="Podnieś ceny o 5–8% na najmniej wrażliwych cenowo produktach i ogranicz najmniej rentowne linie.",
            Priorytet="Wysoki",
            Wplyw="Bezpieczny bufor rentowności")))

    # 2. Koszty stałe za wysokie
    if m["fix_s"] > 0.22:
        recs.append((2, dict(
            Obszar="Koszty stałe",
            Diagnoza=f"Koszty stałe pochłaniają {pct(m['fix_s'])} przychodów ({pl(m['fix'],0)} zł/mc) — to dużo i obciąża wynik niezależnie od sprzedaży.",
            Akcja="ODJĄĆ",
            Rekomendacja="Renegocjuj najem i abonamenty, rozważ częściowy outsourcing zamiast utrzymywania zasobów na stałe.",
            Priorytet="Wysoki",
            Wplyw=f"Oszczędność ~{pl(m['fix']*0.12,0)} zł/mc")))

    # 3. Koszty zmienne za wysokie
    if m["var_s"] > 0.42:
        recs.append((2, dict(
            Obszar="Koszty zmienne",
            Diagnoza=f"Koszty zmienne to aż {pct(m['var_s'])} przychodu — niska marża na samej sprzedaży, mało zostaje na resztę.",
            Akcja="ODJĄĆ",
            Rekomendacja="Renegocjuj ceny z dostawcami, skonsoliduj zakupy i ogranicz marnotrawstwo materiałów/zapasów.",
            Priorytet="Średni",
            Wplyw="Poprawa marży o 2–4 pkt proc.")))

    # 4. Wynagrodzenia za wysokie
    if m["sal_s"] > 0.42:
        recs.append((1, dict(
            Obszar="Zatrudnienie",
            Diagnoza=f"Wynagrodzenia stanowią {pct(m['sal_s'])} przychodów — sprawdź, czy produktywność za tym nadąża.",
            Akcja="ZMIENIĆ",
            Rekomendacja="Przegląd efektywności zespołów; powiąż część wynagrodzeń z wynikami, zanim zwiększysz zatrudnienie.",
            Priorytet="Średni",
            Wplyw="Lepsza efektywność kosztów pracy")))

    # 5. Marketing za niski przy słabym wzroście
    if m["mkt_s"] < 0.04 and m["growth"] < 0.02:
        recs.append((2, dict(
            Obszar="Marketing",
            Diagnoza=f"Budżet marketingowy to tylko {pct(m['mkt_s'])} przychodu, a wzrost wyhamował ({pct(m['growth'])} w 18 mc) — firma jest niedoinwestowana po stronie popytu.",
            Akcja="DODAĆ",
            Rekomendacja="Zwiększ wydatki marketingowe do 6–8% przychodu i mierz ROI kampanii — to najszybsza dźwignia wzrostu.",
            Priorytet="Wysoki",
            Wplyw="Potencjał +10–20% przychodu")))

    # 6. Marketing za wysoki, słabo konwertuje
    if m["mkt_s"] > 0.15 and m["margin"] < 0.08:
        recs.append((1, dict(
            Obszar="Marketing",
            Diagnoza=f"Marketing pochłania {pct(m['mkt_s'])} przychodu, ale marża pozostaje niska — pieniądze słabo konwertują na zysk.",
            Akcja="ODJĄĆ",
            Rekomendacja="Wytnij najsłabsze kanały, przenieś budżet do tych z dodatnim ROI. Tnij wydatki, nie wynik.",
            Priorytet="Średni",
            Wplyw=f"Oszczędność ~{pl(m['mkt']*0.3,0)} zł/mc")))

    # 7. Spadkowy trend przychodów
    if m["growth"] < -0.05:
        recs.append((3, dict(
            Obszar="Trend sprzedaży",
            Diagnoza=f"Przychody spadają — ostatnie 6 mc o {pct(m['growth'])} niżej niż na starcie okresu. To erozja, nie wahanie.",
            Akcja="ZMIENIĆ",
            Rekomendacja="Zdywersyfikuj kanały sprzedaży i odśwież ofertę. Zbadaj, czy to problem rynku, ceny czy konkurencji.",
            Priorytet="Wysoki",
            Wplyw="Zatrzymanie erozji przychodów")))

    # 8. Koszty rosną szybciej niż przychody — dyscyplina kosztowa
    if m["cost_growth"] - m["growth"] > 0.05 and m["margin"] < 0.15:
        recs.append((2, dict(
            Obszar="Dyscyplina kosztowa",
            Diagnoza=f"Koszty rosną szybciej niż przychody (koszty {pct(m['cost_growth'])} vs przychody {pct(m['growth'])} w 18 mc) — nożyce, które zjadają marżę.",
            Akcja="ODJĄĆ",
            Rekomendacja="Zamroź wzrost kosztów stałych do czasu, aż przychody wrosną szybciej. Każdy nowy wydatek powinien mieć przypisany zwrot.",
            Priorytet="Wysoki",
            Wplyw="Ochrona marży przed erozją")))

    # 9. Wysoka zmienność przychodów
    if m["rev_cv"] > 0.18:
        recs.append((2, dict(
            Obszar="Stabilność przychodów",
            Diagnoza=f"Przychody są rozchwiane — zmienność miesiąc do miesiąca na poziomie {pct(m['rev_cv'])}. Trudniej planować koszty i płynność.",
            Akcja="ZMIENIĆ",
            Rekomendacja="Przesuń część sprzedaży na modele cykliczne (abonament, umowy ramowe, retainer), by spłaszczyć wahania i uprzewidywalnić wynik.",
            Priorytet="Średni",
            Wplyw="Bardziej przewidywalny cash flow")))

    # 10. Decyzje biznesowe ciążą na minusie
    if m["dec_eff"] < -1000:
        recs.append((2, dict(
            Obszar="Decyzje operacyjne",
            Diagnoza=f"Dotychczasowe decyzje biznesowe mają łączny efekt {pl(m['dec_eff'],0)} zł/mc ({m['dec_neg']} z {m['dec_cnt']} decyzji negatywnych) — historia kosztuje firmę co miesiąc.",
            Akcja="ZMIENIĆ",
            Rekomendacja="Przejrzyj dziennik decyzji, namierz te najbardziej kosztowne i wprowadź prostą checklistę oceny ryzyka przed kolejnymi ruchami.",
            Priorytet="Średni",
            Wplyw=f"Odzyskanie do {pl(abs(m['dec_eff']),0)} zł/mc")))

    # 11. Decyzje biznesowe działają — powtarzaj
    elif m["dec_eff"] > 1000 and m["margin"] > 0:
        recs.append((1, dict(
            Obszar="Decyzje operacyjne",
            Diagnoza=f"Decyzje biznesowe dokładają łącznie +{pl(m['dec_eff'],0)} zł/mc — zarząd podejmuje trafne ruchy.",
            Akcja="UTRZYMAĆ",
            Rekomendacja="Skodyfikuj to, co działa: opisz udane decyzje jako wzorzec i powtarzaj go przy podobnych okazjach.",
            Priorytet="Niski",
            Wplyw="Powtarzalny dodatni efekt decyzji")))

    # 12. Inwestycje przy stracie — ostrożnie
    if m["margin"] < 0 and m["inv_sum"] > 0:
        recs.append((2, dict(
            Obszar="Inwestycje",
            Diagnoza=f"Firma jest pod kreską, a w portfelu ma {m['inv_cnt']} inwestycji na łącznie {pl(m['inv_sum'],0)} zł (śr. oczekiwany ROI {pct(m['inv_roi']/100)}).",
            Akcja="ZMIENIĆ",
            Rekomendacja="Przy stracie priorytetem jest płynność. Wstrzymaj projekty o najniższym ROI, dokończ tylko te, które szybko zwrócą gotówkę.",
            Priorytet="Wysoki",
            Wplyw="Ochrona płynności")))

    # 13. Inwestycje z dobrym ROI w zdrowej firmie — kontynuuj
    elif m["inv_cnt"] > 0 and m["inv_roi"] > 22 and m["margin"] > 0.08:
        recs.append((1, dict(
            Obszar="Inwestycje",
            Diagnoza=f"Portfel {m['inv_cnt']} inwestycji ma atrakcyjny średni oczekiwany ROI {pct(m['inv_roi']/100)}, a firma stoi na zdrowej marży ({pct(m['margin'])}).",
            Akcja="DODAĆ",
            Rekomendacja="Dokładaj kapitał do projektów o najwyższym ROI i pilnuj realizacji założeń — to one budują przewagę na kolejne kwartały.",
            Priorytet="Średni",
            Wplyw="Wzmocnienie przewagi konkurencyjnej")))

    # 14. Zyskowny i rosnący — reinwestuj
    if m["margin"] > 0.12 and m["growth"] > 0.02:
        recs.append((1, dict(
            Obszar="Rozwój / skalowanie",
            Diagnoza=f"Zdrowa marża ({pct(m['margin'])}) i wzrost ({pct(m['growth'])}) — firma ma paliwo do skalowania.",
            Akcja="DODAĆ",
            Rekomendacja="Reinwestuj część zysku w sprawdzone kanały wzrostu i automatyzację — kuj żelazo, póki gorące.",
            Priorytet="Średni",
            Wplyw=f"Przyspieszenie wzrostu z bazy {pl(m['rev'],0)} zł/mc")))

    # 15. Zdrowa, ale stojąca firma
    if m["margin"] > 0.10 and abs(m["growth"]) <= 0.02:
        recs.append((1, dict(
            Obszar="Stabilność",
            Diagnoza=f"Solidna marża ({pct(m['margin'])}), ale przychody stoją w miejscu ({pct(m['growth'])}).",
            Akcja="DODAĆ",
            Rekomendacja="Wykorzystaj zdrowy wynik do testowania nowych produktów lub rynków — masz bezpieczną poduszkę.",
            Priorytet="Niski",
            Wplyw="Nowe źródła przychodu")))

    # Pula uzupełniająca — dobre praktyki dla firm bez palących problemów
    uzupelniajace = [
        dict(Obszar="Płynność / cash flow",
             Diagnoza=f"Średni miesięczny wynik to {pl(m['profit'],0)} zł — warto zabezpieczyć poduszkę finansową na chudsze miesiące.",
             Akcja="DODAĆ", Priorytet="Niski",
             Rekomendacja="Zbuduj rezerwę gotówki na 3 miesiące kosztów operacyjnych — bezpiecznik na wahania popytu.",
             Wplyw="Odporność na wahania"),
        dict(Obszar="Dywersyfikacja",
             Diagnoza="Sprawdź koncentrację przychodów — uzależnienie od kilku klientów to ciche ryzyko.",
             Akcja="DODAĆ", Priorytet="Niski",
             Rekomendacja="Rozwijaj nowe segmenty/kanały, by żaden pojedynczy klient nie przekraczał ~20% przychodu.",
             Wplyw="Mniejsze ryzyko biznesowe"),
        dict(Obszar="Monitoring wskaźników",
             Diagnoza=f"Marża netto {pct(m['margin'])}, koszty zmienne {pct(m['var_s'])} przychodu — wskaźniki w normie, ale warto je pilnować.",
             Akcja="UTRZYMAĆ", Priorytet="Niski",
             Rekomendacja="Ustaw comiesięczny przegląd KPI (marża, koszty, ROI marketingu) i reaguj na pierwsze odchylenia.",
             Wplyw="Wczesne wykrywanie problemów"),
        dict(Obszar="Optymalizacja procesów",
             Diagnoza="Powtarzalne czynności operacyjne to naturalny obszar na automatyzację.",
             Akcja="ZMIENIĆ", Priorytet="Niski",
             Rekomendacja="Zautomatyzuj fakturowanie i raportowanie — uwolnij czas zespołu na działania przychodowe.",
             Wplyw="Niższe koszty operacyjne"),
    ]

    # Sortuj wg priorytetu, weź max 6, dopełnij do min. 4
    recs.sort(key=lambda x: -x[0])
    out = [r for _, r in recs][:6]
    i = 0
    while len(out) < 4 and i < len(uzupelniajace):
        if uzupelniajace[i]["Obszar"] not in [o["Obszar"] for o in out]:
            out.append(uzupelniajace[i])
        i += 1
    return out[:6]


# Generuj i zapisz (ze slotem R1..R6 dla łatwego lookupu w Excelu)
wiersze = []
for k in klienci:
    kid = k["ID"]
    for i, r in enumerate(rekomendacje(kid), start=1):
        wiersze.append(dict(
            ID=kid, Slot=f"R{i}", Klucz=f"{kid}|R{i}",
            Obszar=r["Obszar"], Diagnoza=r["Diagnoza"], Akcja=r["Akcja"],
            Rekomendacja=r["Rekomendacja"], Priorytet=r["Priorytet"], Wplyw=r["Wplyw"]
        ))

with open(OUT / "rekomendacje.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=list(wiersze[0].keys()))
    w.writeheader()
    w.writerows(wiersze)

# Statystyki
from collections import Counter
per_firm = Counter(w["ID"] for w in wiersze)
akcje = Counter(w["Akcja"] for w in wiersze)
rozk = Counter(per_firm.values())
print(f"Wygenerowano {len(wiersze)} rekomendacji dla {len(klienci)} firm.")
print(f"Rekomendacji na firmę: {dict(sorted(rozk.items()))} (firm wg liczby rekomendacji)")
print(f"Akcje: {dict(akcje)}")
