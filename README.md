
# EdTech Fellowship Cohort 2 – Impact Dashboard (Static Web App)

A single-page dashboard you can host on **GitHub Pages**. It reads the Excel file **in the browser** (no server required) and renders charts that mirror the sections in your reference dashboard (Home, Demographics, Gender, Refugees, PWDs, Revenue, Employee).

## Quick Start

1. **Download** this repository as a ZIP and extract.
2. Keep your Excel as `data/dataset.xlsx` (already included for convenience).
3. Push to **GitHub**:
   - Create a new repo, e.g., `edtech-impact-dashboard`
   - Upload everything in this folder.
   - In Repo settings → **Pages** → Source: `Deploy from a branch` → Branch: `main` → `/ (root)`
4. Visit the GitHub Pages URL to see the dashboard.

## Data Format

The app auto-detects columns. It looks for these (case-insensitive, partial matches included):
- **General**: `Month` or `Month(s)`, `Fellows`/`Fellow`
- **Users**: `Users`, `Active Users`
- **Learners**: `Learners`, `Active Learners`, `Learner (Outcomes Achieved)`
- **Geography**: `Users in Rural Areas`, `Users in Urban Areas` (same pattern for Active Users, Learners, Active Learners)
- **Gender**: `Male Users`, `Female Users`, etc.
- **Refugees**: `Displaced Refugee Users`, `Non-Displaced Refugee Users`, and their Active / Learner variants
- **PWD**: `Users who are PWD`, `Users who are not PWD`, and their Active / Learner variants
- **Revenue**: `Monthly Revenue (GHS)`
- **Investment**: `Investment Raised ($)`
- **Partnerships**: `Number of Partnerships` or `Partnerships`
- **Employee**: `New Employees Hired`, `New Women Employees Hired`

If column names differ slightly (e.g., truncated in exports), the app tries sensible fallbacks.

## Customize Look & Feel

- Edit **assets/styles.css** for colors and layout.
- Edit titles in **index.html** and **assets/app.js** for labels.

## Troubleshooting

- If charts are empty, check that your dataset has the expected columns.
- If GitHub Pages shows a 404 for the Excel, confirm: `data/dataset.xlsx` exists and Pages serves from the **root**.
- Browser blocks are unlikely because it’s same-origin, but ensure the Excel path matches the deployed structure.

## Credits

- Charts: [Chart.js]
- Excel parsing: [SheetJS]
