# Chart Curator for Excel (prototype 0.5.1)

A side panel in Excel that gives a chart the Chart Curator's house style. The chart stays a normal Excel chart, linked to its cells. It runs on the Curator's own code (core.js, from Curator version 1797786547-fe62, with its new bubble charts), so colours, labels, number formats, axes and CAGRs follow the same rules.

## What's in the folder

- `manifest.xml`: tells Excel where the panel lives. You edit one thing in it (step 2).
- `taskpane.html`, `taskpane.css`, `panel.js`, `taskpane.js`: the panel and the part that writes to Excel.
- `core.js`: the Chart Curator's rules, copied unchanged. `bridge.js` turns an Excel chart into what core.js expects.
- `fonts/`, `icons/`: the panel's fonts (Newsreader, Newsreader italic, IBM Plex Sans, IBM Plex Mono) and the ribbon icon.

## The panel's look (0.5)

The panel is its own narrow tool, drawn in the Curator's rulebook: paper ground, hairline rules, square edges, small capitals over a hairline for every section, claret only for the Restyle button and for what's chosen (a claret rule under it, as under the open tab). The selected chart's name sits on a white plate with crop marks, written like a wall label. Restyle and Insert print the Curator's paper ticket; the stub tears off after about four seconds, or on a click. Live changes from the tabs print no ticket. Tabs, settings and what they do are the same as 0.4.

## What the panel covers

Click a chart, press **Restyle selected chart**, then change anything in the five tabs. Each change redraws the chart straight away. Settings are kept with each chart inside the workbook, so they're still there next time.

- **Chart:** each series as bars, a line or a line on a right-hand axis (column + line), stack the bars, gap width, horizontal bars, line markers and thickness, 100% areas, waterfall totals, changes as % of the start and zoom, and CAGR: per segment or one arrow, measured on a series, up to five periods.
- **Colours:** house colours, shades of one colour (how many items, light first), highlight (keep chosen items in colour, the rest in greys, one grey or black), single colour, Others in dark grey, black or a palette colour, and your own colour for any series or bar.
- **Labels:** on or off, 0, 1 or 2 dp or your own Excel format code, position, stack totals (with or without segment labels, turned 90°), which series carry labels, labels that don't fit, units (k, mn, bn), suffix, negatives in brackets.
- **Axes:** value axis Auto, Show or Hide, gridlines, from, to and step for both axes, category labels every nth, label angle, date style.
- **Layout:** title, source line, legend (top, right, bottom or at the end of each line), size presets or your own size, the highlight panel with the red dotted box, and notes on any bar or point.

**New chart from cells** builds any Curator chart type from the cells you select, including waterfalls and bubbles, and marks the Curator's best fit for that table. A bubble chart takes three number columns (across, up, bubble size) and names each bubble from the first column, with labels placed the Curator's way: inside when the name fits, otherwise beside it where it clashes least.

## How some of it works in Excel

- **CAGR, notes, the source line and the highlight panel are Excel shapes** laid over or behind the chart, named after it. They're redrawn each time the chart is. If you move the chart, press Restyle and they follow. A highlight box or a note you drag by hand stays where you leave it.
- **Totals, waterfalls and restyled dates use a hidden sheet called "Curator data"**, which holds their helper numbers and labels. Keep it. After changing the numbers or dates in your table, press Restyle so they catch up.
- **Totals on upright stacks** ride on a hidden line above each stack. **On horizontal stacks** they're one more see-through bar, with the bold number at its start, just past the end of each stack, the way you'd do it by hand.
- **Bubbles** take the colour they'd show at the Curator's 70% over white, since add-ins can't set transparency. Where two bubbles overlap, the one behind doesn't show through; set 30% transparency by hand if that matters.
- **Dates in another style** (1Q24, Q1 24, FY24, Jan-24 and the rest of the Curator's list) are written out as text on the hidden sheet and the chart's labels point there. Picking "As in the cells" points them back at your own cells.

## Done the way you'd do it by hand

Some Curator settings have no direct Excel switch, so the add-in does what you'd do yourself:

- **Sort largest first** (one-series horizontal bars, on by default as in the Curator): the chart reads a sorted copy of your numbers on the hidden sheet, with Others last. Your cells keep their order. Untick it and the chart points back at your cells.
- **Labels that don't fit, moved outside:** the small labels move beside their bar (upright stacks) or above it (sideways stacks), with Excel's leader line back to the bar. They're spaced so they don't overlap.
- **Match its style:** the Curator reads a picture of a chart with Claude, which an add-in can't do. The nearest Excel route is copying the look of another chart: click a chart whose look you like (a chart pasted from a broker's workbook, say), press **Use this chart as the reference** in the Colours tab, then click your chart and press **Copy its look**. It copies colours, labels on or off, decimals, legend, axis, gridlines, gap width, markers and line weight. It doesn't copy the chart type or fonts (text stays in house style), and it can't read a picture.

## Not needed in Excel

- **Copy chart, .pptx, .xlsx and Paste chart:** the chart is already in Excel; copy it to PowerPoint as usual.

## Privacy lock (0.5.1)

The panel carries a lock (a Content Security Policy at the top of `taskpane.html`) that the browser inside Excel enforces. With it, the panel can only:

- load its own files from your host (the pages, scripts, fonts and icons in this folder), and
- load Microsoft's Office library from appsforoffice.microsoft.com, which every Excel add-in needs.

Everything else is blocked: sending data to any other web address, loading scripts, pictures, fonts or pages from anywhere else, and posting forms. The add-in's own code sends nothing out anyway; the lock means a later change can't start doing so by mistake. The only thing it saves is your panel settings, kept on your computer.

What the lock can't cover: Excel itself, and Microsoft's Office library, can send their own usage data to Microsoft, as they do with every add-in. That's outside the add-in's control. The lock also stops the library sending its own usage reports from inside the panel, which doesn't affect how the panel works.

If you change the panel and something stops loading, the lock may be blocking it; the browser's console names what was blocked.

## Setting it up: three things you do by hand

### 1. Put the folder on a web address

Excel only loads a panel from an https web address. A Claude page can't serve it. Two free ways:

- **GitHub Pages:** make a public repository, upload everything in this folder (keep the `fonts` and `icons` folders), then go to Settings > Pages, pick "Deploy from a branch", branch `main`, folder `/ (root)`. After a minute or two the address is `https://YOUR-GITHUB-NAME.github.io/REPOSITORY-NAME`. The code is public that way. It holds no data and nothing about your work.
- **Netlify Drop:** drag the folder onto app.netlify.com/drop. Netlify asks you to sign up to keep the site.

For real use at work, your IT team would host it instead (see "If work Excel blocks it").

### 2. Put that address in the manifest

Open `manifest.xml` in Notepad or TextEdit. Replace every `https://YOUR-HOST` with your address, with no slash at the end. Find and replace does it in one go. Save.

### 3. Load it into Excel

**Excel on the web** (quickest test): open a workbook, go to Home > Add-ins > More Add-ins (on some versions Insert > Add-ins), choose My Add-ins, then "Upload My Add-in", and pick `manifest.xml`.

**Excel on Windows:**
1. Make a folder, for example `C:\AddinManifests`, and put `manifest.xml` in it.
2. Share the folder: right-click > Properties > Sharing > Share. Note the network path, for example `\\YOUR-PC\AddinManifests`.
3. In Excel: File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs. Paste the network path into Catalog Url, press Add catalog, tick "Show in Menu", press OK.
4. Close and reopen Excel. Go to Home > Add-ins > More Add-ins > Shared Folder, pick Chart Curator, press Add.

**Excel on Mac:** copy `manifest.xml` into `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (make the `wef` folder if it isn't there). Restart Excel, then Insert > Add-ins > My Add-ins.

After that, a **Chart Curator** button sits on the Home tab. Press it to open the panel.

## Using it

1. Click a chart in the sheet. The panel shows its name and type.
2. Press **Restyle selected chart** to give it the house style. The line at the bottom says what changed and lists anything Excel refused.
3. Change settings in the tabs. The chart redraws as you go. Gap width, markers, line thickness, legend position and a few others carry over to the next chart, as in the Curator.

To make a new chart: select a table (labels in the first row and column), pick a type and size, press **Insert styled chart**. It lands to the right of the table.

Ctrl+Z doesn't undo a restyle in every Excel version, so try it on a copy of a chart first.

## Good to know

- **Roboto Condensed** must be installed on the computer. Without it, Excel shows a stand-in font. Excel on the web may not have it at all.
- **Needs** Microsoft 365, or Excel 2021 or later. "As cells" needs a recent Microsoft 365 build; older ones fall back to reading the numbers themselves.

## If work Excel blocks it

Signs: no "Upload My Add-in" option, the Trusted Add-in Catalogs setting is greyed out, or Excel says add-ins are turned off. That's your company's setting, not a fault in the panel. IT can deploy it for you from the Microsoft 365 admin centre (Settings > Integrated apps), using this `manifest.xml` and a web address they host it on.

## How it was tested

It hasn't run in real Excel yet. The checks were:

- Every Excel call in `taskpane.js` was type-checked against Microsoft's Office.js definitions, so the property and setting names exist.
- 127 checks ran the real panel page against a stand-in Excel that records what it sets (`tests/`, needs Node and `npm i jsdom`). They covered stacked, clustered, horizontal, line, area, doughnut, scatter, bubble (one and several series), combo and waterfall charts, totals on horizontal stacks, FY and quarter labels, sorting, labels moved outside, copying another chart's look: colours, Others, highlight greys, label ink on dark fills, hidden small labels, number formats, stack totals, segment CAGRs and CAGR arrows (figures checked by hand), end-of-line names, the highlight panel and box, notes, the source line, a box dragged by hand staying put, sizes, the tabs, a new chart from cells, and the panel's plate, ticket and credit line.
- The manifest is well-formed XML. Microsoft's online manifest checker couldn't be reached from here.
- The panel was drawn with a print renderer, not in Excel, so small spacing differences are likely.

What only real Excel will show: whether shapes land exactly on the bars (they're placed from Excel's own plot area and axis numbers), how Excel orders a right-hand legend for stacks, and whether your work Excel allows add-ins at all.

Claude + Imran
