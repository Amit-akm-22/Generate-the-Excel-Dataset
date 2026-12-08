<p align="center">
  <img src="assets/hero-banner.svg" alt="Generate the Excel Dataset — 3D Animated Banner" width="100%" />
</p>

<p align="center">
  <strong>Automated 365-day profit Excel dataset generator (2025) built with Python, <code>openpyxl</code>, and <code>pandas</code>.</strong>
</p>

---

<table>
  <tr>
    <td align="center" width="25%">
      <img src="assets/icon-calendar-3d.svg" width="52" alt="365 Calendar Days" /><br />
      <strong>Full 2025 Calendar</strong><br />
      <sub>365 unique dates, weekdays &amp; months</sub>
    </td>
    <td align="center" width="25%">
      <img src="assets/icon-excel-3d.svg" width="52" alt="Styled Excel Table" /><br />
      <strong>Styled Excel Table</strong><br />
      <sub><code>ProfitTable</code>, filters &amp; frozen header</sub>
    </td>
    <td align="center" width="25%">
      <img src="assets/icon-chart-3d.svg" width="52" alt="Random INR Profit" /><br />
      <strong>Random Profit (0–100)</strong><br />
      <sub>Integer INR values per daily record</sub>
    </td>
    <td align="center" width="25%">
      <img src="assets/icon-shield-3d.svg" width="52" alt="Dual Validation" /><br />
      <strong>Verified Output</strong><br />
      <sub>Reopened <code>pandas</code> + OOXML checks</sub>
    </td>
  </tr>
</table>

<p align="center">
  <img src="assets/pipeline-flow.svg" alt="Animated Generation & Verification Pipeline" width="100%" />
</p>

## Quick Start

```bash
pip install -r requirements.txt
python generate_profit_data.py
```

Outputs and verifies [`profit_data.xlsx`](profit_data.xlsx) (`Profit Records` sheet · rows `2–366`).

<details>
<summary><strong>Dataset Schema &amp; Summary Stats</strong></summary>

| Column | Format / Rule | Sample |
|---|---|---|
| `Record ID` | Sequential `PROFIT-001` – `PROFIT-365` | `PROFIT-001` |
| `Date` | Excel date `yyyy-mm-dd` | `2025-01-01` |
| `Day` | Auto weekday (`datetime`) | `Wednesday` |
| `Month` / `Month Number` | Full month name &amp; `1–12` | `January` / `1` |
| `Profit` | Integer `0–100` (`INR`) | `71` |
| `Currency` / `Category` | Constant tags | `INR` / `Sales` |

- **Verified Totals**: `365` records · Min `INR 0` · Max `INR 100` · Avg `INR 50.77` · Full Year `INR 18,531`

</details>
