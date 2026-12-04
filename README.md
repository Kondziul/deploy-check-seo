# 🔍 Deploy Check SEO

Aplikacja w Streamlit, która porównuje dwa crawle Screaming Frog – **przed** i **po** wdrożeniu –
i pokazuje, co się zmieniło: ocenę deployu, przepływy statusów, usunięte i nowe strony,
podpowiedzi przekierowań 301, strony-sieroty, zmiany tagów i treści. Generuje też raporty
dla zarządu (HTML), zespołu SEO (Excel) i deweloperów (mapa 301).

---

## Uruchomienie

```bash
pip install -r requirements.txt
streamlit run app.py
```

Aplikacja otworzy się w przeglądarce (domyślnie http://localhost:8501).

Plik `.streamlit/config.toml` ustawia limit uploadu na 300 MB na plik (pod Streamlit Cloud).
Lokalnie, przy większych crawlach, można podnieść `maxUploadSize`.
Jeśli folder `.streamlit` nie jest widoczny, to normalne (to folder ukryty).

## Deploy na Streamlit Community Cloud

1. Wypchnij repo na GitHuba (może być prywatne). Crawle nie trafiają do repo – wyklucza je `.gitignore`.
2. Na [share.streamlit.io](https://share.streamlit.io) → **Create app** → wybierz repo, gałąź i plik `app.py`.
3. W **Advanced settings** wybierz wersję Pythona (lokalnie projekt działa na 3.14).
4. Po deployu w **Settings → Sharing** ogranicz dostęp do wybranych osób – domyślnie aplikacja jest publiczna.

Na serwerze nie ma folderu `dane/` z crawlami, więc pliki wgrywa się przez panel boczny.
Przy bardzo dużych crawlach eksportuj tylko potrzebne kolumny (jak w plikach `*_lekki.csv`),
bo darmowy plan ma ograniczoną pamięć RAM.

## Skąd wziąć pliki

W Screaming Frogu: **Internal → filtr All → Export** (CSV). Jeden crawl przed deployem, drugi po.

Pliki można:
- wgrać w panelu bocznym aplikacji, albo
- położyć obok `app.py` (lub w folderze `dane/`) z nazwami zaczynającymi się od `PRZED` i `PO`
  i tym samym końcem, np. `PRZED_lekki.csv` + `PO_lekki.csv` – w panelu pojawi się przycisk ich wczytania.

### Typ strony (`page_type`) – ustawienie w Screaming Frogu

Aplikacja dzieli wyniki na typy stron (product-card, category-listing, blog-post…), jeśli crawl
zawiera kolumnę `page_type`. Zamiast eksportować cały HTML, dodaj w Screaming Frogu ekstrakcję:

1. **Configuration → Custom → Extraction → Add**
2. Nazwa: `page_type`
3. Typ: **XPath**, wyrażenie: `//html/@data-page-type`
   (alternatywnie **Regex**: `data-page-type="([^"]+)"`)
4. Przetestuj na kilku URL-ach (zakładka *Custom Extraction*), potem uruchom pełny crawl.

W eksporcie kolumna nazywa się zwykle `page_type 1` – aplikacja rozpoznaje zarówno `page_type`, jak i `page_type 1`.

> ⚠️ Oba crawle rób z **tą samą konfiguracją** (np. obrazy włączone w obu albo w żadnym).
> Aplikacja ostrzega, jeśli wykryje różnicę.

## Co jest w aplikacji

| Zakładka | Co pokazuje |
|---|---|
| 📊 Przegląd | Ocena deployu 🟢🟡🔴 z listą kwestii, diagram przepływu URL-i PRZED → PO, wykresy statusów, typów stron, indeksowalności, głębokości |
| 🚨 Krytyczne SEO | Wspólne URL-e ze zmianą statusu, indeksowalności, przekierowania, canonicala lub meta robots + szybkie filtry (np. 200 → 404) |
| 🗑️ Usunięte i nowe | Strony, które zniknęły (wg liczby linków) i nowe strony (z oznaczeniem sierot) |
| 🔀 Przekierowania 301 | Usunięte strony i nowe 404 z **automatyczną propozycją celu** – kolumnę docelową można edytować w tabeli |
| 🕸️ Sieroty | Indeksowalne strony bez linków wewnętrznych: które utraciły linki, które są nowe bez linków |
| ✍️ On-page i treść | Zmiany Title / Meta Description / H1 / H2 oraz strony ze znaczną zmianą liczby słów |
| 📥 Raporty | HTML dla zarządu, pełny Excel dla zespołu, mapa 301 dla deweloperów |

Filtry w panelu bocznym (typ zasobu, typ strony, fragment URL) działają na wszystkie zakładki i raporty.

### Jak działają podpowiedzi 301

Dla każdej usuniętej strony aplikacja szuka najbardziej podobnej istniejącej, indeksowalnej strony,
porównując słowa z adresu URL i tytułu (rzadkie słowa, np. nazwy modeli, ważą więcej). Ten sam typ strony
daje bonus. Gdy nic nie pasuje: folder nadrzędny, a w ostateczności strona główna.
Propozycje z pewnością ≥ 50% trafiają od razu do kolumny docelowej – resztę trzeba uzupełnić ręcznie.

## Jak rozwijać aplikację

Cały kod jest w jednym pliku `app.py`, podzielonym na sekcje (mapa na początku pliku).

- **Zmiana progów oceny deployu** – stałe `PROG_...` w sekcji *1. KONFIGURACJA*.
- **Nowa reguła oceny** – w funkcji `evaluate_deploy()` (sekcja 5) dopisz blok:
  ```python
  if warunek:
      add("yellow", "Tytuł kwestii", "Szczegóły", "Rekomendowane działanie")
  ```
  Poziomy: `red`, `yellow`, `ok` (pozytywne), `info`. Reguła od razu pojawi się w aplikacji i raportach.
- **Nowa kolumna z crawla** – dopisz ją do `ANALYSIS_COLUMNS` (i do `NUMERIC_COLUMNS`, jeśli to liczba),
  a polską nazwę do `COL_PL`.
- **Nowa metryka** – policz ją w `compute_bundle()` (sekcja 4) i dodaj do słownika `kpi`.
- **Nowa zakładka** – w `main()` (sekcja 9) dopisz nazwę do listy `st.tabs([...])` i blok `with tabs[n]:`.

## Pomysły na dalszy rozwój

- **Dane o ruchu z Google Search Console / GA4** – połączyć po URL-u i sortować usunięte strony
  po kliknięciach zamiast linków. Dla zarządu to dużo mocniejszy argument.
- **Historia deployów** – zapisywać podsumowanie każdego porównania do pliku i pokazać trend
  (czy błędów i sierot jest z czasem mniej).
- **Porównanie treści** – kolumna `Hash` pozwala wykryć strony, których treść się zmieniła,
  nawet jeśli tagi zostały te same.
- **Weryfikacja przekierowań** – po wdrożeniu 301 wgrać trzeci crawl i sprawdzić, czy stare URL-e
  faktycznie przekierowują na zaplanowane cele.
