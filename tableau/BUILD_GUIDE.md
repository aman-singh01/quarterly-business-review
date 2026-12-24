# The Tableau dashboard, step by step

The finished workbook is [jim-beam-q3-2026.twbx](jim-beam-q3-2026.twbx). Open it in Tableau Public. These steps rebuild it from the two CSV files.

**What it is:** one dashboard that answers "where did Jim Beam lose share, and which stores come first?"

## 1. Set up

1. Install **Tableau Public** (free) from public.tableau.com and create your account.
2. Anything you publish there is visible to everyone. This data is already public, so that is fine.

## 2. Load the data

1. **Connect > Text file >** `sales_monthly.csv`.
2. Drag `accounts.csv` next to it. Tableau draws a line: this is a **relationship**. Set it to `Account = Account`.
3. In **both** tables, click the type icon above `Account` and choose **String**. If it is a number, `010752` turns into `10752`.
4. Set `Month` to **Date**.
5. Go to Sheet 1. Right-click `State` > Geographic Role > **State/Province**. Right-click `County` > Geographic Role > **County**.

## 3. Create the calculated fields

Right-click in the data pane > **Create Calculated Field**. Copy the names exactly, because later fields use earlier ones.

| Name | Formula |
|---|---|
| `Period` | `IF [Month] >= #2026-07-01# AND [Month] < #2026-10-01# THEN "Now" ELSEIF [Month] >= #2025-07-01# AND [Month] < #2025-10-01# THEN "Before" END` |
| `Beam Sales` | `IF [Supplier] = "Jim Beam Brands" THEN [Sales] ELSE 0 END` |
| `Beam Now` | `IF [Period] = "Now" THEN [Beam Sales] ELSE 0 END` |
| `Beam Before` | `IF [Period] = "Before" THEN [Beam Sales] ELSE 0 END` |
| `All Now` | `IF [Period] = "Now" THEN [Sales] ELSE 0 END` |
| `All Before` | `IF [Period] = "Before" THEN [Sales] ELSE 0 END` |
| `Beam Change` | `SUM([Beam Now]) - SUM([Beam Before])` |
| `Beam Change %` | `[Beam Change] / SUM([Beam Before])` |
| `Market Change %` | `SUM([All Now]) / SUM([All Before]) - 1` |
| `Beam Share` | `SUM([Beam Sales]) / SUM([Sales])` |
| `Stores` | `IF [Chain] = "Hy-Vee" THEN "Hy-Vee" ELSE "Everyone else" END` |

**The LOD expression (the advanced part).** It works out one number per store, whatever the chart shows:

| Name | Formula |
|---|---|
| `Store Share Loss` | `{ FIXED [Account] : IF SUM([All Before]) > 0 THEN SUM([Beam Before]) / SUM([All Before]) * SUM([All Now]) - SUM([Beam Now]) END }` |

In words: *if this store had kept last year's Jim Beam share, how much more would it have bought?* A store that simply shrank does not count as a loss.

**The table calculations:**

| Name | Formula |
|---|---|
| `Growth on Last Year` | `SUM([Beam Sales]) / LOOKUP(SUM([Beam Sales]), -12) - 1` |
| `Months Shown` | `LOOKUP(MIN([Month]), 0) >= #2026-01-01#` |
| `Store Rank OK` | `RANK(AVG([Store Share Loss])) <= [Stores shown]` |

**The parameter:** right-click > Create Parameter, name `Stores shown`, Integer, value 15, range 5 to 50, step 5. Then right-click it > Show Parameter. Create it before `Store Rank OK`, which uses it.

## 4. Build five sheets

**Sheet "KPIs".** Double-click `Beam Before`, `Beam Now`, `Beam Change`, `Beam Change %`, `Market Change %`. Show Me > text table. Format as `$#,##0` and `0.0%`.

**Sheet "Share trend".**
1. `Month` to Columns, as **continuous Quarter**. `Beam Share` to Rows. `Stores` to Color.
2. Hy-Vee in brown, everyone else in grey. Axis fixed from 4%, and the title says so: *Jim Beam's share of sales (axis starts at 4%)*.

**Sheet "Monthly growth".** `Month` as continuous Month to Columns, `Growth on Last Year` to Rows, mark type Bar. The first 12 months are empty because there is nothing to compare with. Drag `Months Shown` to Filters and keep True. An ordinary filter on `Month` would remove last year before the calculation could use it.

**Sheet "County map".**
1. Double-click `County`. If places are missing: Map > Edit Locations > State = `State`.
2. `Beam Change` to Color. Use a diverging palette, orange to blue (safe for colour-blind readers), **centre at 0**.

**Sheet "Stores to visit first".**
1. `Store Name` then `Account` to Rows, `Store Share Loss` to Columns, sort descending.
2. `Store Share Loss` gives one value per store but repeats on each row, so right-click it on Columns > Measure > **Average**.
3. Drag `Store Rank OK` to Filters and keep True. Compute it down the table.
4. `Chain` to Color.

## 5. Put it together

1. New Dashboard, fixed size 1200 x 920. KPIs across the top, share and monthly growth on the left, map and stores on the right.
2. **Filter:** show `Chain` as a dropdown and apply it to all sheets.
3. **Action:** Dashboard > Actions > Add Action > Filter. Source: County map. Target: Stores to visit first. Run on: Select.
4. Test both. Pick a chain or a county: the list should still show 15 stores, because the rank is worked out after the filters.
5. Dashboard title: *Jim Beam lost $607,000 in a flat market. Start with Hy-Vee.*

## 6. Check your numbers before publishing

| Check | You should see |
|---|---:|
| `Beam Before` total | $6,918,247 |
| `Beam Now` total | $6,311,290 |
| `Beam Change %` | -8.8% |
| Share at Hy-Vee, Q3 2025 and Q3 2026 | 7.80% and 6.89% |
| Share everywhere else, Q3 2025 and Q3 2026 | 6.04% and 5.65% |
| County with the largest drop | Polk, about -$165,000 |
| First store in the list | Wall To Wall, West Des Moines, about $46,100 |
| Hy-Vee stores in the top 15 | 8 |

If the first store shows a much larger number, `Store Share Loss` is still on Sum. Change it to Average.

## 7. Publish

File > Save to Tableau Public As. Tableau Public needs an extract, not a live CSV: Data Source tab > Extract. The finished workbook already has one.

## Questions you may be asked

- **Why FIXED and not a normal calculation?** The loss must be worked out per store, even when the chart shows chains or counties.
- **Why a rank and not the Top N filter?** Tableau picks a Top N before ordinary filters, so choosing one county could leave two stores. A table calculation runs after them.
- **Relationship or join?** One account has many sales rows. A relationship keeps each table at its own level, so nothing is counted twice.
- **Why share loss instead of sales drop?** A shrinking store buys less of everything. That is not a Jim Beam problem.
