# Order export merger

Merges order exports from five sales channels (CSV, Excel, JSON) into one checked workbook. Sample project with fictional data.

Run: `pip install openpyxl`, then `python merge_orders.py`

Output: `output/orders_merged.xlsx` and `output/orders_merged.csv`

- An order exported twice is kept once, using the version updated last.
- Orders with a missing email, unreadable date, zero quantity, or a total that does not add up are flagged and left out of revenue.
- USD and EUR are totalled separately. No currency conversion is done.
- The Summary sheet proves every input row is accounted for.

To add a channel, add one block to `CHANNELS` at the top of the script.
