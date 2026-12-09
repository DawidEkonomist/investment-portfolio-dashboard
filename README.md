# Panel Analityka Finansowego (Excel + Python + SQL)

Dashboard w Excelu dla analityka finansowego. Wybierasz firmę z jednej listy, a cały skoroszyt przelicza się sam: wskaźniki, rachunek wyników, rekomendacje i wykresy.

![Panel główny](panel-analityka-finansowego/screenshots/panel.png)

## W liczbach

- 50 firm z 10 branż, 18 miesięcy danych (firmy fikcyjne, dane wygenerowane w Pythonie)
- 3034 formuły w skoroszycie, bez wartości wpisanych na sztywno
- 223 rekomendacje z 15 reguł (rentowność, koszty, zmienność przychodów, decyzje, inwestycje)
- 5 zapytań SQL (CTE, `RANK`, `ROW_NUMBER`, kohorty branżowe), które zasilają arkusz rankingów

## Jak to jest zbudowane

```
Python (generator danych) → SQLite + zapytania SQL → Excel (openpyxl)
```

| | |
|---|---|
| ![Analiza firmy](panel-analityka-finansowego/screenshots/analiza-firmy.png) | ![Rankingi z SQL](panel-analityka-finansowego/screenshots/rankingi.png) |

## Gdzie co jest

Cały projekt, opis uruchomienia i gotowy plik `Analityk_Finansowy.xlsx` są w folderze **[panel-analityka-finansowego](panel-analityka-finansowego/)**.

Więcej moich projektów: [profil GitHub](https://github.com/DawidEkonomist) · [symfonis.pl](https://symfonis.pl)
