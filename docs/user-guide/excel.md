# Excel

> Understand a workbook, compute over large tables, and fill in sheets and charts.

## What the agent knows

- The **top of the active sheet**: its first rows, about 8,000 characters.
- The **cells you selected**, if any.

With the document tools enabled by your organization, the agent can also see
every sheet of the workbook, read any range, search the whole workbook and
compute over a full table, even one with hundreds of thousands of rows.

## What you can ask

| Goal | Example |
|---|---|
| Explore | *Which sheets does this workbook contain, and what is in each?* |
| Explain | *What does this sheet track? Which column holds the amounts?* |
| Compute | *What is the total amount per region?* |
| Filter and compute | *Average deal size for the "Enterprise" segment?* |
| Find | *Find the rows that mention "ACME".* |
| Write a table | *Write this summary as a table starting at cell B2 of a new sheet "Summary".* |
| Add a chart | *Add a column chart of the totals per region.* |
| Explain a selection | Select a range, select **Quote the selection**, then *What stands out in these figures?* |

## How the agent computes

The agent does not add up numbers itself. It asks Excel's data, through the
add-in, for a **sum, count, average, minimum or maximum**, optionally grouped
by a column and filtered on one value. The result is exact, even on a very
large table, and the rows are not sent to the agent.

For a computation to work, the sheet should be a simple table: **headers in the
first row**, one record per row. You can name columns by their header
(*"Amount"*) or by their letter (*"column F"*).

## What the agent can change

![A table of totals and a column chart written by the agent, next to the data](../images/user-excel-chart.png)

With the document tools, the agent can:

- write values or formulas into a range, starting from a cell you name;
- add a sheet;
- add a chart (column, bar, line, pie, area or scatter) from a range. The chart
  is placed to the right of all the data of the sheet, so that it hides nothing.

Undo a change with **Ctrl+Z** (**⌘+Z** on Mac). Your organization can require
your approval before each change: see
[Approve or reject a change](working-with-the-agent.md#approve-or-reject-a-change).

## Good to know

- **One table per sheet.** Computations take the first row of the used area as
  headers. A sheet with several tables side by side, or titles above the
  headers, gives wrong results: point the agent at the right range.
- **One filter at a time**: a computation filters on one value of one column.
  Grouped results show the 50 largest groups.
- **Values, not formatting.** The agent reads values and formulas, not colors,
  comments or existing charts.
