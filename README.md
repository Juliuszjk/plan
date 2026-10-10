# Plan zajęć – grupa 4

I rok lekarski niestacjonarny UMB, semestr zimowy 2026/2027: zajęcia wspólne + grupa 4.

**Strona:** https://juliuszjk.github.io/plan/

GitHub Actions 4 razy dziennie sprawdza [harmonogramy na stronie UMB](https://www.umb.edu.pl/s,160/Harmonogramy_zajec),
pobiera najnowszy plik `i_rok_lekarski_niestacjonarny_*.xlsx` i, jeśli się zmienił, przebudowuje `docs/index.html`.
Przy każdej nowej wersji skrypt porównuje plan z poprzednim (`data/schedule.json`) i dopisuje listę zmian
(przeniesione, zmiana godzin, nowe, odwołane, zmiana szczegółów) do `data/history.json`. Lista jest na dole strony.
Zakładka **Przedmioty** pokazuje tabelkę z góry arkusza (liczba godzin, liczebność grup, gdzie się odbywają zajęcia).

Ręczne uruchomienie: zakładka **Actions → Aktualizacja planu → Run workflow**.

Lokalnie:

```sh
pip install -r requirements.txt
python build.py            # pobierz i zbuduj, jeśli plan się zmienił
python build.py --force    # zbuduj zawsze
python build.py --offline  # zbuduj z data/plan.xlsx bez pobierania
```

Grupę zmienia stała `GROUP` w `build.py`.
