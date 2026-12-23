# CMN Carbon Tracker

Free, open-data **Global Carbon Market Intelligence Tracker** built for [Carbon Market Network](https://carbonmarketnetwork.com/carbon-tracker/).

## What It Tracks
- **12,015+ carbon offset projects** across **6 major registries** (`Verra`, `Gold Standard`, `ACR`, `CAR`, `ART TREES`, `Isometric`)
- **2.74B+ credits issued**, **1.60B+ retired**, **1.14B+ remaining** across **154 countries/territories**
- **VVB (Verifier) & Project Developer Leaderboards**
- **Side-by-side Country & Registry Comparison**
- **Interactive World Map, Vintage Charts & CSV Export**

## Data Source & Auto-Sync
- Primary source: [UC Berkeley Carbon Trading Project — Voluntary Registry Offsets Database (VROD)](https://gspp.berkeley.edu/berkeley-carbon-trading-project/offsets-database)
- Macro emissions: [World Bank Open Data API](https://data.worldbank.org/) (`EN.GHG.CO2.MT.CE.AR5`)
- Automated weekly refresh via **GitHub Actions** (`.github/workflows/update-data.yml`).
- Zero paid APIs, zero server costs.

## License
Code is MIT; underlying registry data remains subject to UC Berkeley / respective registry terms.
