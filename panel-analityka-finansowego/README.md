# Panel Analityka Finansowego

Interaktywny dashboard analityka finansowego zbudowany w Excelu, zasilany danymi generowanymi w Pythonie i analizą w SQL. Wybierasz firmę z jednej listy rozwijanej, a cały skoroszyt — wskaźniki, rachunek wyników, rekomendacje i wykresy — przelicza się automatycznie.

Projekt pokazuje pełny łańcuch pracy analityka: **generowanie danych (Python) → analiza (SQL) → prezentacja (Excel BI)**.

![Panel główny](screenshots/panel.png)

---

## Spis treści
- [Najważniejsze cechy](#najważniejsze-cechy)
- [Stack technologiczny](#stack-technologiczny)
- [Zrzuty ekranu](#zrzuty-ekranu)
- [Struktura projektu](#struktura-projektu)
- [Jak uruchomić](#jak-uruchomić)
- [Co projekt demonstruje](#co-projekt-demonstruje)
- [O danych](#o-danych)
- [Licencja](#licencja)

## Najważniejsze cechy

- **Pełna interaktywność z jednego pola** — wybór firmy w jednej liście rozwijanej przelicza cały skoroszyt. Pod spodem działa ukryty arkusz-silnik oparty na `INDEX`/`MATCH`.
- **100% na formułach** — 3034 formuły, zero błędów. Żadna wartość nie jest wpisana „na sztywno"; wszystko liczy się dynamicznie.
- **Pogłębiona analiza pojedynczej firmy** — rachunek wyników miesiąc po miesiącu (18 miesięcy), dziennik decyzji biznesowych, portfel inwestycji oraz karty wskaźników (m.in. zmienność przychodów, najlepszy i najsłabszy miesiąc, łączny efekt decyzji).
- **Silnik rekomendacji** — 223 rekomendacje generowane wg 15 reguł (rentowność, dyscyplina kosztowa, zmienność przychodów, wpływ decyzji, inwestycje) w stylu mieszanym: twarda diagnoza liczbowa + komentarz doradcy.
- **Warstwa SQL** — baza SQLite z pięcioma zapytaniami analitycznymi (CTE, funkcje okna `RANK` i `ROW_NUMBER`, `JOIN`-y, kohorty branżowe) zasilającymi arkusz rankingów.
- **Pięć wykresów**, w tym **dynamiczny pierścień struktury kosztów** reagujący na wybór firmy.
- **Realistyczne dane** — 50 firm, 10 branż, firmy zdrowe / stabilne / zagrożone (marże od −20% do +40%), z sezonowością przychodów.

## Stack technologiczny

| Warstwa | Technologia |
|---|---|
| Generowanie i przetwarzanie danych | Python (`csv`, `random`, `statistics`) |
| Budowa skoroszytu | Python + `openpyxl` |
| Baza i analizy | SQLite + SQL |
| Prezentacja | Excel (formuły, formatowanie warunkowe, wykresy) |

## Zrzuty ekranu

### Panel główny
Wybór firmy, kluczowe wskaźniki, status rentowności, rachunek wyników i rekomendacje — wszystko sterowane jedną listą.

![Panel główny](screenshots/panel.png)

### Analiza pojedynczej firmy
Pełny obraz wybranej firmy: rachunek miesiąc po miesiącu, dziennik decyzji, portfel inwestycji oraz dynamiczny wykres struktury kosztów.

![Analiza firmy](screenshots/analiza-firmy.png)

### Rankingi (SQL)
Wyniki zapytań SQL: TOP 10 i dół 10 firm wg marży, kohorty branżowe i liderzy wzrostu.

![Rankingi](screenshots/rankingi.png)

## Struktura projektu

```
.
├── generuj_dane.py            # 1. generuje syntetyczne dane (5 plików CSV)
├── silnik_rekomendacji.py     # 2. liczy wskaźniki i tworzy rekomendacje
├── baza_sql.py                # 3. buduje bazę SQLite i uruchamia zapytania
├── buduj_excel.py             # 4. składa interaktywny skoroszyt
├── zapytania.sql              # udokumentowane zapytania SQL
├── Analityk_Finansowy.xlsx    # gotowy dashboard (efekt końcowy)
├── analityk.db                # baza SQLite
├── dane/                      # dane wejściowe (CSV) + wyniki zapytań
├── screenshots/               # zrzuty ekranu do README
├── requirements.txt
└── LICENSE
```

## Jak uruchomić

Wymagany Python 3.10 lub nowszy.

```bash
pip install -r requirements.txt

python generuj_dane.py          # tworzy dane w katalogu dane/
python silnik_rekomendacji.py   # dolicza rekomendacje
python baza_sql.py              # buduje analityk.db oraz wyniki zapytań SQL
python buduj_excel.py           # składa Analityk_Finansowy.xlsx
```

Dane są generowane deterministycznie (`random.seed(2026)`), więc każde uruchomienie daje dokładnie ten sam wynik.

Bazę `analityk.db` otworzysz w darmowym [DB Browser for SQLite](https://sqlitebrowser.org) — w zakładce *Execute SQL* możesz odpalić zapytania z pliku `zapytania.sql` i zobaczyć wyniki na żywo.

## Co projekt demonstruje

- **Modelowanie i generowanie danych** — proceduralne tworzenie spójnego, realistycznego zbioru (sezonowość, zróżnicowana kondycja firm, powiązane tabele).
- **SQL na poziomie analitycznym** — CTE, funkcje okna, agregacje, kohorty oraz łączenie warunków na policzonych wskaźnikach.
- **Automatyzacja Excela w Pythonie** — budowa złożonego, w pełni formułowego skoroszytu z `openpyxl`: walidacja danych, formatowanie warunkowe, wykresy, nawigacja między arkuszami.
- **Logika biznesowa** — przełożenie surowych wskaźników finansowych na konkretne, czytelne rekomendacje (co dodać, co odjąć, co zmienić, co utrzymać).
- **Dbałość o jakość** — automatyczna weryfikacja przeliczenia (zero błędów) i spójny, dopracowany design.

## O danych

Wszystkie dane są **syntetyczne** i generowane proceduralnie — nie odwzorowują żadnych prawdziwych firm ani danych wrażliwych. Zbiór celowo zawiera mieszankę firm zdrowych, stabilnych i zagrożonych, aby analizy i rekomendacje były sensowne i zróżnicowane.

## Licencja

MIT — szczegóły w pliku [LICENSE](LICENSE).
