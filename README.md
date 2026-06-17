# Excel-samler

En gratis Streamlit-webapp, der kombinerer mange `.xlsx`-filer til én samlet Excel-workbook.

## Funktioner

- Upload mange Excel-filer ad gangen.
- Vælg om resultatet skal være:
  - én fane pr. fil/fane, eller
  - én lang samlet fane.
- Vælg første fane, alle faner eller bestemte faner manuelt.
- Bevarer almindelig Excel-formatering: cellefarver, skrifttyper, talformater, kolonnebredder, rækkehøjder, merged cells, kommentarer, links og formler.
- Ved én lang samlet fane indsættes en tydelig skillerække med filnavn og fanenavn.

## Begrænsninger

Open-source Excel-håndtering i Python kan ikke garantere 1:1-kopi af alle avancerede Excel-elementer. Makroer, pivottabeller, slicers, indlejrede billeder og nogle grafer kan gå tabt eller ikke kopieres korrekt. Almindelig celledata og celleformatering bevares bedst.

## Lokal kørsel

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy på Streamlit Community Cloud

1. Upload filerne i denne mappe til et GitHub-repository.
2. Gå til Streamlit Community Cloud.
3. Opret en ny app fra GitHub-repositoriet.
4. Vælg `app.py` som hovedfil.
5. Deploy.
