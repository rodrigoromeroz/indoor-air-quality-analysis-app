# Indoor Air Quality Analysis App

A web app to run an indoor air quality inspection under the Spanish standard UNE 171330:2024, from the field visit to the final report. The interface is in Spanish.

I built it for a relative who does these inspections for a living. A report that took hours of copying numbers into Word now comes out with one button.

## What it analyses

- **Comfort and ventilation**: temperature, relative humidity, CO₂ and CO at each sampling point, compared with the outdoor reading.
- **Particles**: PM2.5 and particle counts at 0.5 µm and 5 µm.
- **Chemicals**: volatile organic compounds (VOCs).
- **Airborne microbiology**: bacteria and fungi in cfu/m³, from the plate counts.
- **HVAC hygiene**: visual inspection of each element, surface samples (bacteria and fungi) and deposited dust, with different limits for supply and return air.

Each value is checked against the limits for the IDA class of the room and gets a traffic light: meets the comfort criterion, above the criterion, or above the limit. The app then writes the conformity statement and the proposed text for each section.

## Features

- Four steps: field readings, HVAC inspection, lab results and report.
- Traffic light on every reading as you type it.
- One button builds the Word report (from your own Word template) and the Excel tables.
- Works on phone, tablet and desktop, and installs to the home screen.
- Export a visit to a file and load it on another device.

## Privacy

- No server. Visits, photos and templates stay in the browser of the device (IndexedDB).
- The Word and Excel files are built inside the browser.
- This repository has code only. No reports, templates or client data.

## Technology Stack

- **App**: one HTML file with plain JavaScript and CSS.
- **Engine**: Python (`py/`), running in the browser with Pyodide.
- **Documents**: python-docx and openpyxl, shipped as wheels in `wheels/`.
- **Build**: none. Any static host works.

## Run it

```bash
python3 -m http.server 8080
```

Then open http://localhost:8080. The first report downloads Pyodide (about 25 MB) and keeps it cached.

To get a Word report you need to load your own template first (home screen → Plantillas Word).
