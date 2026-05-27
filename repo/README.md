# Assignment Radar

En lokal webbapp för att läsa uppdragsloggen från Excel och visa:

- uppdrag som är besvarade
- uppdrag dar CV ska skrivas eller anpassas
- uppdrag som inte är aktuella, med anledning från loggens kommentar/anledning

## Rekommenderat lokalt läge

Starta databasservern:

```powershell
& "C:\Program Files\Python314\python.exe" server.py
```

Öppna sedan `http://127.0.0.1:8765` och välj en `.xlsx`, `.xls` eller `.csv` export av loggen. Filen importeras till `data\assignment_radar.sqlite`.

Om du öppnar `index.html` direkt fungerar appen fortfarande med webbläsarens lokala cache, men då används inte SQLite-databasen.
