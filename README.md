# Willfreight daily truck report

Fills the daily truck profit workbook from Wilogix (trips, fuel logs) and Vuma (expenses, receipts, transfers).
Only the four log tabs, the Cash & Banks opening balances (from Vuma) and the Customers opening balances (rolled forward) are written.
Truck Summary, Customers, Cash & Banks, Daily Trend and Charts calculate themselves. The workbook opens on Truck Summary (there is no Start Here tab).

## Files

| File | Purpose |
|---|---|
| `template/daily_truck_report_template.xlsx` | The workbook with empty logs. Assumptions, opening balances and customer opening balances are kept here. |
| `fill_report.py` | Writes the four logs from the extracts below and prints a JSON summary with exceptions. |
| `config.json` | Name mappings: customers, wallets to accounts, Vuma categories to report categories, fuel treatment fallback. |

## Daily run

Period: `:start` is the first day of the month being reported, `:end` is today (Harare date).
On the 1st of a month, report the whole previous month.

1. Run the queries below with read-only SELECTs and save each result's `v` text exactly as returned
   into `data/trips.txt`, `data/fuel.txt`, `data/expenses.txt`, `data/ledger.txt` and `data/balances.txt` (one record per line).
1b. Customer balances at month start: roll last month forward. Run steps 1-4 for the whole previous month into
   `data_prev/` (expenses can be left empty; it only needs trips, fuel and collections), recalculate it, and write
   Customers column F (Outstanding now) per customer to `data/customer_openings.json` as `{"<customer>": <amount>}`.
   For the first month this is done, the previous month's own openings come from the template.
2. Optional: write `data/fuel_rules.json` as `{"<Wilogix client name>": "<Fuel treatment>"}` from the
   Client rules tab of the "Willfreight Report Rules" sheet. Without it, `config.json` is used.
3. `python3 fill_report.py --data data --month-start :start --fuel-rules data/fuel_rules.json --customer-openings data/customer_openings.json --out "out/Wilfreight Logistics Daily Truck Report YYYY-MM-DD.xlsx"`
4. Recalculate the output with the xlsx skill's `recalc.py`; it must report zero errors.
5. Check: the summary's `cash_expenses_total` equals the Vuma expense total for the period, `transfers_total`
   equals the Vuma transfer plus disbursement total, Truck Summary revenue equals `revenue_total`, and each
   Cash & Banks closing balance equals `vuma_closing_by_account` (total `vuma_closing_total`): the tab's own
   "Difference vs Vuma" column and its "Vuma check" row must show 0.

Layout: Cash & Banks reads Account | Opening | Receipts in | Transfers in | Transfers out | Expenses paid | Closing |
Vuma closing | Difference. Customers reads Customer | Outstanding at month start | + Revenue | - Collected |
- Credit notes | Outstanding now | % of total. Truck Summary takes cash from 'Cash & Banks'!G6 and collections from 'Customers'!D6.

### Vuma wallet balances (Supabase project `tutwkppuyfduzcskhkve`)

Cash & Banks lists Vuma's USD wallets only; opening = balance before `:start`, closing = balance at `:end`.

```sql
with o as (select id from organisations where slug='wilfreight'),
mv as (
 select to_wallet_id w, entry_date d, amount_cents a from ledger_entries where organisation_id=(select id from o) and to_wallet_id is not null
 union all
 select from_wallet_id, entry_date, -amount_cents from ledger_entries where organisation_id=(select id from o) and from_wallet_id is not null
)
select 'BALANCES' k, string_agg(concat_ws('|', w.name, w.type, (coalesce(sum_open,0)/100.0)::numeric(12,2), (coalesce(sum_close,0)/100.0)::numeric(12,2)), E'\n' order by w.name) v
from wallets w left join (select w, sum(a) filter (where d < :start) sum_open, sum(a) filter (where d <= :end) sum_close from mv group by w) b on b.w=w.id
where w.organisation_id=(select id from o) and not w.is_system and w.currency='USD'
  and (w.is_active or coalesce(b.sum_close,0)<>0);
```

### Wilogix (Supabase project `ameqpvqxjqgjisggoklo`)

```sql
with km as (select trip_id, sum(distance_km) km from mileage_logs where trip_id is not null group by 1),
t as (
  select (tr.actual_return at time zone 'Africa/Harare')::date d, tr.number, v.reg_number truck, coalesce(c.name, tr.client_name) client,
    regexp_replace(coalesce(tr.origin,'')||' to '||coalesce(tr.destination,''), '[|\n\r]+', ' ', 'g') route,
    case when i.voided_at is null then i.invoice_number end inv_no, tr.invoiced_amount, tr.revenue, tr.estimated_revenue, km.km,
    case when i.voided_at is null then i.invoice_date end inv_date, case when i.voided_at is null then i.zoho_sync_status end zs
  from trips tr left join vehicles v on v.id=tr.vehicle_id left join clients c on c.id=tr.client_id
    left join km on km.trip_id=tr.id left join invoices i on i.id=tr.invoice_id
  where tr.status='completed' and (tr.actual_return at time zone 'Africa/Harare')::date between :start and :end
),
f as (
  select fl.log_date d, v.reg_number truck, coalesce(c.name, t.client_name) client, t.number trip, fl.litres, fl.total_cost, fl.paid_through, fl.funding
  from fuel_logs fl left join vehicles v on v.id=fl.vehicle_id left join trips t on t.id=fl.trip_id left join clients c on c.id=t.client_id
  where fl.log_date between :start and :end
)
select 'TRIPS' k, string_agg(concat_ws('|', d, number, truck, client, route, coalesce(inv_no,''), coalesce(invoiced_amount::text,''),
    coalesce(revenue::text,''), coalesce(estimated_revenue::text,''), coalesce(round(km,1)::text,''), coalesce(inv_date::text,''), coalesce(zs,'')),
    E'\n' order by d, number) v from t
union all
select 'FUEL', string_agg(concat_ws('|', d, truck, coalesce(client,''), coalesce(trip,''), litres, round(total_cost,2), coalesce(paid_through,''), coalesce(funding,'')),
    E'\n' order by d, truck) from f;
```

### Vuma (Supabase project `tutwkppuyfduzcskhkve`)

```sql
with o as (select id from organisations where slug='wilfreight'),
e as (
  select e.expense_date d, coalesce(e.truck_reg,'') truck, coalesce(c.name,'') cat, (e.amount_cents/100.0)::numeric(12,2) amt, coalesce(w.name,'') wallet,
    regexp_replace(coalesce(e.memo,''), '[|\n\r]+', ' ', 'g') memo, coalesce(r.number,'') req, coalesce(e.ratification,'') rat, coalesce(e.check_result,'') chk, e.created_at,
    regexp_replace(coalesce(r.title,''), '[|\n\r]+', ' ', 'g') title
  from expenses e left join expense_categories c on c.id=e.category_id left join wallets w on w.id=e.wallet_id left join requests r on r.id=e.request_id
  where e.organisation_id=(select id from o) and e.expense_date between :start and :end
    and not exists (select 1 from ledger_entries x where x.reverses_entry_id=e.ledger_entry_id)
  union all
  -- an expense from an earlier month reversed in this period: the cash came back, so it goes in as a negative line
  select rv.entry_date, coalesce(e2.truck_reg,''), coalesce(c2.name,''), (-rv.amount_cents/100.0)::numeric(12,2), coalesce(tw.name,''),
    'Correction: expense dated '||to_char(orig.entry_date,'DD Mon YYYY')||' was reversed in Vuma, so the cash came back', '', 'not_needed', 'clean', rv.created_at, ''
  from ledger_entries rv join ledger_entries orig on orig.id=rv.reverses_entry_id left join wallets tw on tw.id=rv.to_wallet_id
    left join expenses e2 on e2.ledger_entry_id=orig.id left join expense_categories c2 on c2.id=e2.category_id
  where rv.organisation_id=(select id from o) and rv.entry_date between :start and :end and orig.entry_date < :start
),
l as (
  select le.entry_date d, le.type, coalesce(fw.name,'') fw, coalesce(tw.name,'') tw, (le.amount_cents/100.0)::numeric(12,2) amt, coalesce(le.counterparty_name,'') cp,
    regexp_replace(coalesce(le.memo,'')||case when le.reference is not null and le.reference<>'' then ' ('||le.reference||')' else '' end, '[|\n\r]+', ' ', 'g') memo, le.seq
  from ledger_entries le left join wallets fw on fw.id=le.from_wallet_id left join wallets tw on tw.id=le.to_wallet_id
  where le.organisation_id=(select id from o) and le.entry_date between :start and :end and le.type <> 'expense'
)
select 'EXPENSES' k, string_agg(concat_ws('|', d, truck, cat, amt, wallet, memo, req, rat, chk, title), E'\n' order by d, created_at) v from e
union all
select 'LEDGER', string_agg(concat_ws('|', d, type, fw, tw, amt, cp, memo), E'\n' order by d, seq) from l;
```

## Truck by Day tab

Part of the template, so every run includes it; `fill_report.py` needs no change. One row per truck, one column per
day, with a month-to-date column. The yellow cell switches the measure between Revenue, Trip costs and repairs, and
Contribution (revenue less trip costs and repairs). It reads only the Trips and Expense Log tabs, counts days up to
the as-at date, and its "Check vs Truck Summary" cell must show 0 for all three measures. Running costs and company
overheads are monthly accruals and are not spread across days there; see Truck Summary and Daily Trend.

## Rules the fill applies

- Tithes and church giving (description contains "tithe" or "seed") are company giving: overhead "Corporate Social
  Responsibility" in the report, "Donations & CSR" in Zoho. Better still, record them in Vuma under Corporate Social Responsibility.
- Client fuel rules are matched on the Wilogix client name (or its mapped report name). Keep the Sheet's names equal to Wilogix's.

- Revenue counts on the trip completion date. Amount used, in order: invoiced amount, trip revenue, estimated revenue,
  then 0.9 x logged km for Bakers Inn. Anything else is written as 0 and listed as an exception.
- Cash expenses come from Vuma. Reversed and declined expenses are left out. An expense from an earlier month that is reversed
  in this period goes in as a negative line, because the cash came back this month.
- Fuel funding comes from Wilogix (`fuel_logs.funding`, set per client and trip since 18 Dec 2026): `client_deducted` becomes an Expense Log
  line deducted from the customer, `client_funded` is not our cost, `self_funded` is already a Vuma cash expense. A conflict with the Client
  rules sheet is flagged and Wilogix wins. A log with no funding yet falls back to the old rule: paid by the client and the client's
  fuel treatment is "Deduct by credit note". Fuel we paid for is already a Vuma cash expense and is not added again.
- Expense descriptions read "<Vuma request title>: <expense note>", so the report says what the money was for as well as how it
  was spent. The category rules (description keywords, insurance check, tithe/seed) read the note only.
- Receipts are Vuma collections. Transfers are Vuma transfers and payouts; payouts with the same date, accounts and note are combined.
- A customer or account missing from the workbook lists is added to the next empty row and reported, so its opening balance can be entered.

## What still needs a person

- Truck running costs and fixed overheads on the Assumptions tab.
- Anything not recorded in Wilogix or Vuma will not appear. Record it at the source rather than in the workbook.

## Weekly report (Monday morning)

Covers Monday to Sunday of the week just ended, compared with the week before. The workbook holds its own data:
the daily report's log tabs (Trips, Expense Log, Receipts Log, Transfers Log) from the 1st of the month (or from the
comparison Monday, if earlier) to Sunday, plus Cash & Banks, Customers and Assumptions. Every summary figure is a
formula over the logs, so a manual edit to a log line flows through. The only typed numbers outside the logs are
inputs: opening balances at the first log date (worked back from the daily report's Sunday balances) and Assumptions.

Dates: `:week_end` is yesterday (Sunday), `:week_start` is 6 days earlier, the comparison week is the 7 days before.
Logs start at the earlier of the comparison Monday and the 1st of `:week_end`'s month.

1. Months to process: from the template's month (Assumptions B3) or the first month the logs touch, whichever is
   earlier, to `:week_end`'s month, in calendar order. Months before the first log month are only there to roll
   customer balances forward. For each month:
   - Extract with the three queries above (Wilogix, Vuma, Vuma wallet balances). For the month holding `:week_end`, use
     `:start` = its first day and `:end` = `:week_end`. For an earlier month, use the whole month. Save into `data/<YYYY-MM>/`
     (including `balances.txt`) and write `fuel_rules.json` there as for the daily run.
   - Customer openings: for every month after the template's month, write the previous month's recalculated
     Customers column F (rows 7-46, keyed by column A) to `data/<YYYY-MM>/customer_openings.json` and pass it below.
     The template's month uses the template's own openings.
   - `python3 fill_report.py --data data/<YYYY-MM> --month-start <YYYY-MM-01> --fuel-rules data/<YYYY-MM>/fuel_rules.json [--customer-openings data/<YYYY-MM>/customer_openings.json] --out "out/weekly/month <YYYY-MM>.xlsx" > out/weekly/summary_<YYYY-MM>.json`
   - Freeze it BEFORE recalculating, so a Monday run does not accrue Monday's costs:
     `python3 weekly_report.py freeze --workbook "out/weekly/month <YYYY-MM>.xlsx" --as-at <:week_end, or month end for an earlier month>`
   - Recalculate it with the xlsx skill's `recalc.py` (zero errors). Its Cash & Banks "Difference vs Vuma" must be 0.
   Finish each month (fill, freeze, recalculate) before starting the next.
2. `python3 weekly_report.py build --week-end <:week_end> --monthly "out/weekly/month <YYYY-MM>.xlsx" [--monthly "out/weekly/month <earlier YYYY-MM>.xlsx"] --summary out/weekly/summary_<YYYY-MM of :week_end>.json [--summary out/weekly/summary_<earlier YYYY-MM>.json]`
   Pass `--monthly` only for the months the logs touch. Give the summary of `:week_end`'s month first; when the logs touch two
   months, also give the earlier month's summary: its exceptions dated on or after the previous Monday are included.
   It names the file `out/Wilfreight Logistics Weekly Report <period>.xlsx`, e.g. `16-22 November 2026` (or `27 October - 2 November 2026`),
   and prints a JSON block whose `"output"` is the path.
3. Recalculate the weekly workbook with `recalc.py` (zero errors).
4. `python3 weekly_report.py verify --weekly "<the path build printed>" --monthly "out/weekly/month <YYYY-MM of :week_end>.xlsx"`
   must print `"status": "ok"`: the CHECKS block on Details is all 0, and month to date, cash and customer balances
   equal the daily report.

Wording: the week just ended is the "current reporting week"; the week before it is the "previous week".

Tabs: Week Summary (one printed page: headline in A7; profit and loss and operations and cash for both weeks with change,
change % and the biggest change; best and weakest truck; needs attention; month to date), Details (key ratios, cash detail,
top five customers, five biggest non-fuel costs, checks), By Truck (each measure as current / previous / change, plus a ranking
by contribution), By Customer, By Day, Costs, Exceptions, the four logs, Cash & Banks, Customers, Assumptions.
Each measure has its own colour on every tab; the darker shade is the current reporting week, the lighter one the previous week.
The Monday in Week Summary B3 is the one input that sets both weeks.

Limits: when the comparison week falls in the previous month, the current Assumptions are used for it too, and customers
that appear only in the previous month's Customers tab are not split out on By Customer for the previous week.

## Reading the workbook (was the Start Here tab)

- Yellow cells are inputs, light blue are formulas (do not type over), navy/blue are headings.
- Truck net profit = revenue, less trip costs, less repairs, less running costs accrued daily (licence and insurance, Cartrack, depreciation).
  Net profit = all trucks' net profit, less company overheads. Overheads are not split across trucks.
- Expense Log: 'Applies to' is a truck, or 'Overhead'. The Check column flags a category not on the Assumptions lists.
- Overheads with a monthly amount on Assumptions accrue daily; logged lines for that category are not counted twice.
- Revenue counts on the trip completion date. Client fuel settled by credit note is a truck fuel cost and is deducted from the customer.
- 'In Zoho?' is N until the line is posted in Zoho (Zoho runs a few days behind).
