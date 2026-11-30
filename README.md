# Walmart Incentive MAP Checker

Flags SKUs where the MAP price in Metabase is higher than the New Price in a Walmart incentive report, then exports the result to Excel.

## Run
- Windows: double-click `start_windows.bat`
- Mac: double-click `start_mac.command`
- Or run `pip install -r requirements.txt` and then `python app.py`, and open http://127.0.0.1:5050

You need Python 3.9 or newer. Metabase credentials are read from `.env`.

## Steps in the app
1. Upload the Walmart Incentives Report (.xlsx). It reads the `Incentives` sheet.
2. Tick the incentive type. "Walmart Funded Incentive" is ticked by default.
3. Click **Connect & load columns**. The app logs in to Metabase, finds the `products` table in `VV_live_inv`, and guesses the SKU, MAP and quantity columns. Check those picks before you run.
4. Click **Run**. Results show on screen. **Download** saves the Excel file.

## Downloads
There are two download buttons:

**Download MAP > New Price SKUs** gives you only the flagged SKUs, plus a Summary sheet.

**Download full worked sheet** gives you:
| Sheet | Contents |
|---|---|
| Full Worked Sheet | Every filtered SKU with a Status column. Status is one of: MAP > New Price (shaded red), MAP blank in Metabase, OK (MAP <= New Price), Not in Metabase |
| MAP > New Price | The flagged SKUs only |
| Not in Metabase | Filtered SKUs with no match in the products table |
| Summary | Counts and run details |

SKUs are matched without regard to case or extra spaces. A SKU is flagged only when MAP is greater than New Price. A blank MAP is never flagged.
