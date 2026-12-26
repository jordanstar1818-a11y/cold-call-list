# cold-call-list

Cold call list for **ClipCraft Studios** (ads, content clipping and websites for local businesses) in Charlotte, NC.

## Files

- `ClipCraft_Charlotte_Cold_Call_List.xlsx`: the list. Open it in Excel or Google Sheets.
  - **How to use**: quick guide.
  - **Call List**: 93 local businesses with phone, area, what to pitch and a source link. Yellow columns are for you to fill in while calling (website check, date called, outcome, follow-up date, notes).
  - **Progress**: counts that update on their own.
  - **Script**: opener, hooks for each business type, pricing, objections and voicemail.
- `scripts/build_list.py`: rebuilds the workbook from scratch (`python3 scripts/build_list.py`, needs `openpyxl`). **Careful:** it overwrites the workbook, so any call notes you've typed in will be lost.
- `scripts/leads_batch2.py`: the second batch of leads (detailing, cleaning, landscaping, boutiques, tattoo, med spa, bakeries, pressure washing), read by `build_list.py`.

Phone numbers came from public directory listings (linked in the Source column) and may be out of date, so confirm them before calling.
