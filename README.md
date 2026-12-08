# OfferBoard

My internship/job hunt tracker. Started as a pink Google Sheet, outgrew it.

Paste a job link and it fills in the company, role, location, platform, date and time for you. Status, days left and the charts all update on their own. Dark and light mode, all in Excel.

A few things I like about it: a new note + focus every week, a GitHub-style heatmap of the days I added stuff, a funnel, a 3D pie, a little garden that grows as tasks get closed, and a forecast of the next few weeks.

| dark | light |
|---|---|
| ![dark](docs/dark.png) | ![light](docs/light.png) |

<sub>screenshots use demo data, the real file starts empty</sub>

## Forecasting

Tasks added per week is a time series, so the board forecasts it.

- **Model**: Holt's linear exponential smoothing written as plain Excel formulas (hidden `_data` sheet, columns AG–AT). It learns level + trend from the last 12 finished weeks, predicts 4 weeks ahead and draws an 80% band that widens the further out it goes. α and β are editable there.
- **Clear-by date**: open tasks ÷ how many I closed per week over the last 4 weeks.
- **Pace check**: this week so far vs what the model expected by today.

It needs about 4 weeks of history before it trusts itself. Until then it shows a rough average and says so.

## Using it

1. Download `excel/OfferBoard.xlsm` (or grab it from Releases [OfferBoard v1.0](https://github.com/renaissancenath/Offerboard/releases/tag/v1.0))
2. Right-click it → Properties → tick **Unblock** → OK. Windows blocks macros in downloaded files, this lets them run
3. Open it and click **Enable Content**

Now paste any job link into the **Link** column on the Tasks tab. It starts empty, so everyone begins at zero.

- **Theme**: the small theme box under the title on the Dashboard
- **Done**: pick ✔ from the dropdown in the Done column, or set Stage to Done / Offer / Rejected. **Closed On** fills in by itself
- **Delete a link** and it offers to clear the rest of that row

Rather not run macros? Use `OfferBoard.xlsx` instead. Everything works except the link reading, you just type company and role yourself. The macro code is in `excel/vba/` if you want to read it first.

The link reading only runs on Windows Excel. On Mac it falls back to whatever is in the URL.

