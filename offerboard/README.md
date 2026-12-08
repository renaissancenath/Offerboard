# OfferBoard

My internship/job hunt tracker. Started as a pink Google Sheet, outgrew it.

Paste a job link and it fills in the company, role, location, platform, date and time for you. Status, days left and the charts all update on their own. Dark and light mode in Excel, plus a Tableau version.

A few things I like about it: a new note + focus every week, a GitHub-style heatmap of the days I added stuff, a funnel, a 3D pie, a little garden that grows as tasks get closed, and a forecast of the next few weeks.

| dark | light |
|---|---|
| ![dark](docs/dark.png) | ![light](docs/light.png) |

<sub>screenshots use demo data (`OFFERBOARD_DEMO=1`)</sub>

## Forecasting

Tasks added per week is a time series, so the board forecasts it.

- **Excel**: Holt's linear exponential smoothing written as plain formulas (hidden `_data` sheet, columns AG–AT). It learns level + trend from the last 12 finished weeks, predicts 4 weeks ahead and draws an 80% band that widens the further out it goes. α and β are editable there.
- **Tableau**: its built-in exponential smoothing on the same series, 4 weeks ahead, 80% band (see `tableau/BUILD.md`).
- **Clear-by date**: open tasks ÷ how many I closed per week over the last 4 weeks.
- **Pace check**: this week so far vs what the model expected by today.

It needs about 4 weeks of history before it trusts itself. Until then it shows a rough average and says so.

## Excel

1. Download `excel/OfferBoard.xlsm` (or grab it from Releases)
2. Right-click it → Properties → tick **Unblock** → OK. Windows blocks macros in downloaded files, this lets them run
3. Open it and click **Enable Content**

Now paste any LinkedIn / Internshala / Naukri / Indeed link into the **Link** column on the Tasks tab. It starts empty, so everyone begins at zero.

- **Theme**: the Light / Dark box at the top right of the Dashboard
- **Done**: put ✔ in the Done column, or set Stage to Done / Offer / Rejected. **Closed On** fills in by itself
- `ExportForTableau` (Alt + F8) writes `tableau/tasks.csv`

Rather not run macros? Use `OfferBoard.xlsx` instead. Everything works except the link reading, you just type company and role yourself. The macro code is in `excel/vba/` if you want to read it first.

The link reading only runs on Windows Excel. On Mac it falls back to whatever is in the URL.

## Tableau

Export from Excel (Alt + F8 → `ExportForTableau`), then follow [tableau/BUILD.md](tableau/BUILD.md). It's about 15 minutes and works in any Tableau version. Forecasting there is Tableau's own exponential smoothing, 4 weeks ahead with an 80% band.

## Rebuilding

Both files come out of `scripts/`, so to change a colour or move a chart:

```
pip install xlsxwriter matplotlib
python scripts/make_art.py      # the leaves
python scripts/build_excel.py
```

The file starts empty, so everyone begins at zero and it grows with you (room for 10,000 tasks). To build one with your own list, put it in a `my_tasks.json` (it's gitignored) and run `python scripts/build_excel.py my_tasks.json YourName`. That makes `excel/MyBoard.xlsx`, which stays on your machine.

---

Renaissance Nath · [LinkedIn](https://www.linkedin.com/in/renaissancenath)
