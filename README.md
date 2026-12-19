# Analizator ogłoszeń nieruchomości

Aplikacja Streamlit do zbiorczej analizy maksymalnie 20 linków do polskich ogłoszeń nieruchomości. Wyniki prezentuje w tabeli i umożliwia eksport do XLSX oraz CSV.

## Uruchomienie lokalne

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

## Publikacja na Render

Repozytorium zawiera `render.yaml`. W Render wybierz **New → Blueprint**, połącz konto GitHub i wskaż to repozytorium. Render odczyta konfigurację i utworzy usługę web.

## Obsługiwane portale

Otodom, OLX, Morizon, Gratka, Nieruchomosci-online, Domiporta, Adresowo, GetHome i RynekPierwotny. Portal może blokować automatyczne pobieranie lub nie udostępniać wszystkich pól. Brakujących danych aplikacja nie zgaduje.

## Ważne

- Limit: 20 linków na jedną analizę.
- Aplikacja nie przechowuje historii ogłoszeń w bazie.
- Nie należy traktować automatycznie odczytanych danych jako zweryfikowanej wyceny lub oferty; sprawdź je na stronie źródłowej.
- Darmowy plan Render może usypiać usługę po okresie bezczynności.
