# xlsx-downgrade

A workbook made in Microsoft 365 often uses functions that Excel 2016 does not have, such as
`IFS` or `XLOOKUP`. In Excel 2016, those cells show their last saved value until the workbook
recalculates, and then `#NAME?`. Microsoft offers no fix for Excel 2016.

xlsx-downgrade is a VBA macro that rewrites such formulas with functions that Excel 2010, 2013
and 2016 already have. The converted file is an ordinary workbook, and it needs neither the
macro nor an add-in to work.

The macro converts `IFS`, `SWITCH`, `CONCAT`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, the simple cases
of `XLOOKUP` and `XMATCH`, and the `@` operator. It does so in cells, in defined names, in
conditional formatting and in data validation. Every other new function is listed in a report,
together with the reason why the macro left it as it is.

## Converting a workbook

Take a workbook `Budget.xlsx` that shows `#NAME?` in Excel 2016. You import the macro into
`Budget.xlsx` itself and run it once. The macro saves a converted copy next to the original,
and the original file stays as it was.

1. Download `xlsx-downgrade.bas` from the [Releases](../../releases) page.
2. Open `Budget.xlsx` in Excel.
3. Press **Alt+F11** to open the VBA editor. In the *Project* pane on the left, click
   **VBAProject (Budget.xlsx)**, then choose **File → Import File...** and pick
   `xlsx-downgrade.bas`. A module named **XlsxDowngrade** appears. Close the VBA editor.
4. Press **Alt+F8**, choose **DowngradeActiveWorkbook** and click **Run**.
5. Answer the first question. **Yes** converts a copy. **No** is a dry run, which changes
   nothing and only produces the report.
6. Answer the second question. **Yes** also makes dates and decimal points independent of the
   computer's regional settings, as described in [Regional settings](#regional-settings).

The macro saves the copy as `Budget (Excel 2016).xlsx` in the same folder and adds a sheet
named **Downgrade report** to it.

What happens to the imported macro depends on the type of the file:

- **An `.xlsx` file cannot hold macros.** The copy `Budget (Excel 2016).xlsx` comes out
  without the macro. Close `Budget.xlsx` without saving, and the macro is gone.
- **An `.xlsm` file keeps its macros.** The copy of a workbook such as `Rent.xlsm` therefore
  contains the macro as well. The macro does no harm there. To remove it, open the copy, press
  **Alt+F11**, right-click **XlsxDowngrade** and choose **Remove**. Close the original without
  saving, or remove the macro from the original in the same way.

If you want a copy that never contained the macro, import the macro into a new blank workbook
instead, which **Ctrl+N** creates. Switch back to the workbook you want to convert and run the
macro from **Alt+F8**, where it is listed as **'Book1'!DowngradeActiveWorkbook**. Close the
blank workbook without saving afterwards.

If Excel refuses to run the macro, your organisation's policy probably blocks macros. The tool
cannot work then.

### The report

The **Downgrade report** sheet lists every cell, name and rule that needed work. Each line
shows the original formula and either the new formula or the reason why the macro left the
formula as it is. A dry run puts the same report into a new workbook.

### Keeping the macro for every workbook

If you convert files often, you can keep the macro in your Personal Macro Workbook,
`PERSONAL.XLSB`. Excel opens this hidden workbook at every start, so its macros are available
in every workbook.

1. If you have never used the Personal Macro Workbook, create it first. Choose
   **View → Macros → Record Macro**, set *Store macro in* to **Personal Macro Workbook** and
   click **OK**. Then choose **View → Macros → Stop Recording** straight away.
2. In the VBA editor, click **VBAProject (PERSONAL.XLSB)** and import `xlsx-downgrade.bas` as
   above.
3. When you close Excel, answer **Save** to the question about the Personal Macro Workbook.

The macro is then listed in **Alt+F8** as **PERSONAL.XLSB!DowngradeActiveWorkbook**. You can
add a button for it under **File → Options → Quick Access Toolbar**: choose commands from
*Macros*, select **PERSONAL.XLSB!DowngradeActiveWorkbook** and click **Add**.

To update the macro, right-click **XlsxDowngrade** in the VBA editor, choose **Remove** and
answer *No* to the question about exporting. Then import the new `xlsx-downgrade.bas`.

## What is converted

The left column shows a formula as Microsoft 365 writes it, and the right column shows what
the converted copy contains.

| In Microsoft 365 | In the converted copy |
|---|---|
| `IFS(A1>1,"a",A1>0,"b")` | `IF(A1>1,"a",IF(A1>0,"b",NA()))` |
| `IFS(A1>1,"a",TRUE,"b")` | `IF(A1>1,"a","b")` |
| `SWITCH(B1,"x",1,"y",2,0)` | `IF(B1="x",1,IF(B1="y",2,0))` |
| `CONCAT("n: ",A1:B2)` | `"n: "&A1&B1&A2&B2` |
| `TEXTJOIN("-",FALSE,A1:A3)` | `A1&"-"&A2&"-"&A3` |
| `TEXTJOIN("-",TRUE,A1:A3)` | `MID(IF(A1="","","-"&A1)&IF(A2="","","-"&A2)&IF(A3="","","-"&A3),2,32767)` |
| `MAXIFS(C:C,B:B,"Prague")` | `IFERROR(AGGREGATE(14,6,C:C/(ISNUMBER(C:C)*(B:B="Prague")),1),0)` |
| `MINIFS(C:C,B:B,">5")` | `IFERROR(AGGREGATE(15,6,C:C/(ISNUMBER(C:C)*ISNUMBER(B:B)*(B:B>5)),1),0)` |
| `XLOOKUP(A1,B:B,C:C)` | `INDEX(C:C,MATCH(A1,B:B,0))` |
| `XLOOKUP(A1,B:B,C:C,"none")` | `IF(ISNA(MATCH(A1,B:B,0)),"none",INDEX(C:C,MATCH(A1,B:B,0)))` |
| `XMATCH(A1,B:B)` | `MATCH(A1,B:B,0)` |
| `@A1:A9` | `A1:A9` |

### What is left as it is

Some formulas cannot be converted safely, and the macro reports them instead of changing them.

**`IFS`** is left as it is when it has an odd number of arguments.

**`SWITCH`** is left as it is when the tested expression uses `RAND` or `RANDBETWEEN`. The
expression is repeated in every `IF`, and a random function would give a different value each
time.

**`CONCAT` and `TEXTJOIN`** expand each range into its cells, row by row. They are left as
they are when a range is a whole column or row, has more than 200 cells, is a table reference
or is a defined name. The same holds when an argument can return several values, as in
`CONCAT(IF(A1:A9>0,B1:B9,""))`. `TEXTJOIN` is also left as it is when its delimiter spans
several cells, or when *ignore_empty* comes from a cell.

**`MAXIFS` and `MINIFS`** are converted only when every criterion is written in the formula,
such as `"Prague"`, `5` or `">5"`. A criterion that comes from a cell or is calculated, such
as `D1` or `">"&D1`, is only known when the formula runs, so the formula is left as it is. The
same holds for wildcards (`*`, `?`, `~`), dates written as text, text comparisons such as
`">b"`, and ranges of different sizes.

**`XLOOKUP` and `XMATCH`** are converted for an exact or a wildcard match that searches from
the first item. Both ranges must be plain references to a single row or column, and they must
have the same size. A defined name is left as it is, because its size cannot be seen in the
formula. So is a lookup value that holds several values, a search for the next smaller or
larger item, and a search from the last item or by binary search.

**`@`** is saved in the file as the function `SINGLE`. The macro removes it where Excel 2016
picks a single value in the same way: outside any function, and in front of a single cell.
Inside a function that accepts ranges, such as `SUM(@A1:A9)`, removing it would change the
result, so the formula is left as it is. The same applies in array formulas.

**Other new functions**, such as `FILTER`, `UNIQUE`, `SORT`, `LET`, `LAMBDA` and `TEXTSPLIT`,
are reported with the reason. For `FILTER`, the report says: *"FILTER: returns several values
that spill into neighbouring cells; Excel 2016 cannot spill, so this must be rebuilt by hand"*.

### Rules for every formula

The macro changes a cell only when it can convert every new function in it. A result longer
than 8192 characters, or nested more than 64 functions deep, exceeds Excel's limits, so the
macro reports it instead of writing it.

Array formulas, entered with Ctrl+Shift+Enter, are converted as well. A macro can enter an
array formula of at most 255 characters, counted in Excel's internal form, which is longer
than the formula you see. The macro enters a longer array formula in pieces of at most 255
characters.

Defined names, conditional formatting and data validation get the same conversions as cells.
A defined name is a formula with a name, such as `Rate` for `=0.21`, which a cell then uses as
`=A1*Rate`. After rewriting a conditional formatting rule or a data validation rule, the macro
reads the rule back and compares it with what it meant to write. If Excel stored anything
else, the macro puts the original rule back and reports it.

Excel 2016 keeps a hidden name such as `_xlfn.IFS` for each new function it finds in a file.
These names are unused and harmless. Excel does not let a macro delete them, so they stay in
the copy.

### Where the result differs slightly

The converted `MAXIFS` and `MINIFS` skip error values in the ranges, where the originals would
return the error. A number written as a criterion, such as `5`, matches only numbers and not
the text `"5"`. Whole columns work, but they calculate more slowly.

A range that `CONCAT` or `TEXTJOIN` expanded stays fixed. When you later insert rows inside
`A1:A10`, the converted formula does not include the new cells, while the original
`CONCAT(A1:A10)` would.

`MATCH` treats `*`, `?` and `~` as wildcards, and `XLOOKUP` does not. The macro escapes these
characters in text written in the formula, so `"a*"` becomes `"a~*"`. In a value that comes
from a cell, they still act as wildcards.

With *if_not_found*, the converted `XLOOKUP` checks for a missing match with
`IF(ISNA(MATCH(…)))` rather than with `IFERROR`. An error value in the found cell is then
returned, just as `XLOOKUP` returns it. The price is a second `MATCH`.

## Regional settings

A workbook written in Sweden contains `=TEXT(F127,"ÅÅÅÅMMDD")`, which gives `20261113` there.
On a Czech computer the same formula gives `pátek1113`. Excel reads the letters inside `TEXT`
with the regional settings of the computer that calculates the formula, and the file does not
record which language the author used.

When you answer **Yes** to the second question, the macro makes three kinds of things
independent of the regional settings.

### Date formats in `TEXT`

The macro rebuilds a date format written in `TEXT` from `YEAR`, `MONTH` and `DAY`, which mean
the same in every language. The example becomes
`YEAR(F127)&TEXT(MONTH(F127),"00")&TEXT(DAY(F127),"00")`. Hours, minutes and seconds work the
same way, with `HOUR`, `MINUTE` and `SECOND`.

The macro recognizes the author's language from the letters of the format:

| Language of the regional settings | Year, month, day |
|---|---|
| English | `YYYY`, `MM`, `DD` |
| Czech, Slovak, Polish | `RRRR`, `MM`, `DD` |
| Swedish, Norwegian, Danish | `ÅÅÅÅ`, `MM`, `DD` |
| German | `JJJJ`, `MM`, `TT` |
| Dutch | `JJJJ`, `MM`, `DD` |
| French | `AAAA`, `MM`, `JJ` |
| Spanish, Portuguese | `AAAA`, `MM`, `DD` |
| Italian | `AAAA`, `MM`, `GG` |

Some formats mean different things in different languages. `tt:mm` is hours and minutes in
Swedish, but day and month in German. The macro reports such a format instead of guessing.
Month and weekday names, such as `MMMM` and `DDDD`, and 12-hour times with `AM/PM` are left as
they are, and the report says so.

### Decimal separators

A formula such as `SUBSTITUTE(FIXED(D139,2,TRUE),".",".")` is meant to write a number with a
decimal point, for example the amount in a payment QR code. It replaces only the separator
that the author's computer used. The macro changes it to
`SUBSTITUTE(FIXED(D139,2,TRUE),MID(1/2,2,1),".")`. `MID(1/2,2,1)` is the decimal separator of
whichever computer calculates the formula, so the result has a decimal point everywhere.

Some formulas with the same aim cannot be repaired this way. The report points them out with
a suggestion:

- `SUBSTITUTE(D139&"",",",".")`
- `SUBSTITUTE(TEXT(D139,"0,00"),",",".")`
- `SUBSTITUTE(FIXED(D139,2),",",".")`, where `FIXED` without `TRUE` as its third argument
  also writes thousands separators.

### Cells in the system date format

A cell in Excel's default date format shows `13.11.2026`, `11/13/2026` or `2026-11-13`,
depending on the computer. The macro gives such cells the fixed format `yyyy-mm-dd`. A cell
with a custom format, such as `dd.mm.yyyy`, already looks the same everywhere, and the macro
leaves it alone.

Number formats inside `TEXT`, such as `"0,00"`, are not handled yet. Whether the comma is a
decimal separator or a thousands separator depends on the author's language, and the formula
does not say which.

## Roadmap

Done so far:

- **Minimum version** (0.1): `IFS` and `CONCAT`, the report with statistics, the dry run, and
  the conversion of a copy.
- **The functions of Excel 2019** (0.2 and 0.3): `SWITCH`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, and
  array formulas over 255 characters.
- **Newer functions** (0.4): the simple cases of `XLOOKUP` and `XMATCH`, and `@`. Every other
  new function is reported with an explanation.
- **Regional settings** (0.5): date formats in `TEXT`, the decimal separator in
  `SUBSTITUTE(FIXED(…))`, and cells in the system date format.
- **Formulas outside cells** (0.6): defined names, conditional formatting and data validation.

Possible next steps:

- **Criteria built from a cell** in `MAXIFS` and `MINIFS`, such as `">"&D1`, which is common
  with dates.
- **`LET`**, by replacing each name with its value.
- **`XLOOKUP` over defined names**, which needs the size of each name from the workbook.
- **Number formats in `TEXT`**, with an explicit choice of the author's language.
- **An add-in** (`.xlam`) with its own button, as an alternative to the `.bas` file. This has
  low priority. A downloaded add-in must be unblocked once, and some IT policies block add-ins.
- **Excel 2007 as a target**, as the last step. Most of it is mechanical. The function names
  with a dot from Excel 2010 go back to their old names, so `STDEV.S` becomes `STDEV` and
  `RANK.EQ` becomes `RANK`. Functions from Excel 2013 with a formula equivalent are rewritten,
  so `IFNA(x,y)` becomes `IF(ISNA(x),y,x)`. Excel 2007 has no `AGGREGATE`, so `MAXIFS` and
  `MINIFS` would need `MAX(IF(…))` array formulas. Some functions would only be reported, such
  as `NETWORKDAYS.INTL` with a custom weekend, `FORMULATEXT` and `SHEET`. File features such as
  slicers, sparklines and new chart types stay out of scope.

## Development

The VBA source is kept in [`src/`](src) as plain-text `.bas` modules. One command builds and
tests everything:

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -Test -EnableVbaAccess
```

The build merges the converter modules into the release file `dist\xlsx-downgrade.bas`,
without the tests. It then builds `dist\xlsx-downgrade.xlsm` from that file and `Tests.bas`,
and runs the unit tests and the conversion of a generated sample workbook in the installed
Excel. The release file is therefore exactly the code that was tested.

Importing modules needs Excel's setting *Trust access to the VBA project object model*.
`-EnableVbaAccess` turns the setting on for the build and restores the previous state
afterwards. If a build is interrupted, the next build restores the setting.

| Module | What it does |
|---|---|
| `FormulaLexer.bas` | Splits a formula into tokens, such as strings, quoted sheet names and table references. |
| `A1Ref.bas` | Reads A1 references and expands ranges into cells. |
| `FormulaRewriter.bas` | Holds the rewrite rules. It works on formula text only. |
| `Downgrade.bas` | Holds the macro you run: it makes the copy, converts the formulas and writes the report. |
| `Tests.bas` | Holds the unit tests, which `RunAllTestsAndShow` runs. |

## License

[MIT](LICENSE)
