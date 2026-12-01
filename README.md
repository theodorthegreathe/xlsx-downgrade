# xlsx-downgrade

A colleague sends you a workbook made in Microsoft 365, and you open it in Excel 2016. At first
the cells show the values they had when the workbook was saved. Once Excel recalculates, some
of them show `#NAME?`. In the formula bar, those formulas have a prefix in front of some
functions, for example `=_xlfn.IFS(A1>1,"big",TRUE,"small")`.

Deleting the prefix does not help, because Excel 2016 does not have these functions at all.
`IFS`, `XLOOKUP` and others came with later versions of Excel, and the prefix `_xlfn.` is how
an older Excel marks a function it does not know. Microsoft offers no update that adds them to
Excel 2016 or older versions.

xlsx-downgrade is a VBA macro that rewrites such formulas with functions that Excel 2010, 2013
and 2016 already have. The converted file is an ordinary workbook, and it needs neither the
macro nor an add-in to work.

The macro converts `IFS`, `SWITCH`, `CONCAT`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, the simple cases
of `XLOOKUP` and `XMATCH`, and the `@` operator. It does so in cells, in defined names, in
conditional formatting and in data validation. Every other new function is listed in a report,
together with the reason why the macro could not convert it.

For Excel 2007, which also lacks the functions of Excel 2010 and 2013, a second macro goes one
step further. [Converting for Excel 2007](#converting-for-excel-2007) describes it.

The macro has a second, optional task. A workbook can give different results on computers
with different regional settings, for example a date written as `20261113` in Sweden and as
`pátek1113` in Czechia. On request, the macro rewrites such formulas so that they give the same
result everywhere. [Optional: the same result in every country](#optional-the-same-result-in-every-country)
describes this task.

## Converting a workbook

Imagine you have an affected workbook, `Budget.xlsx`. The macro converts it into a copy that
works in an older Excel version. You can run the macro in the newer Excel, before you pass the
file on, or in the older Excel, where the file already does not work properly. The original
`Budget.xlsx` stays as it was.

The macro has two versions. Choose based on the target Excel version:

- **Excel 2010, 2013, or 2016**: the macro `DowngradeActiveWorkbook` converts the functions
  that came with Excel 2019 and Microsoft 365. The copy is named `Budget (Excel 2016).xlsx`.
- **Excel 2007**: the macro `DowngradeTo2007` also converts the functions of Excel 2010 and
  2013. The copy is named `Budget (Excel 2007).xlsx`.

### Steps common to both macros

1. Download `xlsx-downgrade.bas` from the [Releases](../../releases) page.
2. Open `Budget.xlsx` in Excel. If you have edited it, save it first: the macro copies the
   file as it was last saved.
3. Press **Alt+F11** to open the VBA editor. In the *Project* pane on the left, click
   **VBAProject (Budget.xlsx)**, then choose **File → Import File...** and pick
   `xlsx-downgrade.bas`. A module named **XlsxDowngrade** appears. Close the VBA editor.
4. Press **Alt+F8**.
5. Choose either **DowngradeActiveWorkbook** (for Excel 2010–2016) or **DowngradeTo2007**
   (for Excel 2007), and click **Run**.
6. Answer the first question. **Yes** converts a copy. **No** is a dry run, which changes
   nothing and only produces the report.
7. Answer the second question with **No**, unless you need the optional task described in
   [Optional: the same result in every country](#optional-the-same-result-in-every-country).
8. Close `Budget.xlsx` without saving. The macro was only needed for this one run.

The macro copies `Budget.xlsx`, as it was last saved, into the same folder. It converts the
copy and adds a sheet named **Downgrade report** to it. The imported macro was never saved in
`Budget.xlsx`, so the copy does not contain it, even for an `.xlsm` workbook.

The macro copies the file instead of letting Excel save a copy for a reason. In Excel 2016,
a save started by a macro writes the built-in Currency and Accounting formats in their US
form, with negative numbers in brackets, such as `_("Kč"* #,##0.00_);_("Kč"* (#,##0.00);…`.
A copied file keeps the formats as they were, and the macro saves its changes with Excel's
own Save command, which keeps them too.

If Excel refuses to run the macro, your organisation's policy probably blocks macros. In this
case the tool cannot function.

### The report

The **Downgrade report** sheet lists every cell, name and rule that the macro has modified,
and every one it could not convert. Each line shows the original formula and either the new
formula or the reason why the macro left the formula as it is. A dry run puts the same report
into a new workbook.

### Keeping the macro for every workbook

If you convert files often, you can keep the macro in your Personal Macro Workbook. Just as
Word opens the template `Normal.dotm` at every start, Excel opens the Personal Macro Workbook,
a hidden workbook named `PERSONAL.XLSB`. Its macros are therefore available in every workbook.

1. If you have never used the Personal Macro Workbook, create it first. Choose
   **View → Macros → Record Macro**, set *Store macro in* to **Personal Macro Workbook** and
   click **OK**. Then choose **View → Macros → Stop Recording** straight away.
2. In the VBA editor, click **VBAProject (PERSONAL.XLSB)** and import `xlsx-downgrade.bas` as
   above.
3. When you close Excel, answer **Save** to the question about the Personal Macro Workbook.

The macros are then listed in **Alt+F8** as **PERSONAL.XLSB!DowngradeActiveWorkbook** and
**PERSONAL.XLSB!DowngradeTo2007**. You can add a button for one or both under
**File → Options → Quick Access Toolbar**: choose commands from *Macros*, select the one you
use most, and click **Add**.

To update the macro, right-click **XlsxDowngrade** in the VBA editor, choose **Remove** and
answer *No* to the question about exporting. Then import the new `xlsx-downgrade.bas`.

## What the macro converts, and what it cannot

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

### What the macro cannot convert

Some formulas cannot be converted safely. The macro leaves them as they are and lists them in
the report.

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

## Converting for Excel 2007

An office that still works with Excel 2007 receives `Budget.xlsx`, which uses `STDEV.S`,
`IFNA` and `MAXIFS`. Excel 2007 lacks not only the functions of Excel 2019 and Microsoft 365,
but also those that came with Excel 2010 and Excel 2013. Microsoft never added them to
Excel 2007 by an update.

The `DowngradeTo2007` macro also converts the functions of Excel 2010 and 2013. See
[Converting a workbook](#converting-a-workbook) for the steps. The macro names the copy
`Budget (Excel 2007).xlsx` and applies these extra conversions:

| In Excel 2010 to 2016 | In the copy for Excel 2007 |
|---|---|
| `STDEV.S(A1:A9)` | `STDEV(A1:A9)` |
| `PERCENTILE.INC(A1:A9,0.9)` | `PERCENTILE(A1:A9,0.9)` |
| `NORM.S.DIST(A1,TRUE)` | `NORMSDIST(A1)` |
| `T.DIST.2T(A1,8)` | `TDIST(A1,8,2)` |
| `RANK.AVG(A1,A1:A9)` | `RANK(A1,A1:A9)+(COUNTIF(A1:A9,A1)-1)/2` |
| `IFNA(MATCH(A1,B:B,0),0)` | `IF(ISNA(MATCH(A1,B:B,0)),0,MATCH(A1,B:B,0))` |
| `DAYS(B1,A1)` | `INT(B1)-INT(A1)` |
| `CEILING.MATH(A1,0.5)` | `-INT(-A1/0.5)*0.5` |
| `MAXIFS(C:C,B:B,"Prague")` | `{=MAX(IF(ISNUMBER(C:C)*(B:B="Prague"),C:C))}` |

About forty statistical functions of Excel 2010 only got a new name with a dot, and they go
back to their old names, so `RANK.EQ` becomes `RANK` and `NORM.DIST` becomes `NORMDIST`.
Other functions get a formula with the same result. Among them are `T.DIST`, `T.INV`,
`CHISQ.DIST`, `F.DIST`, `CONFIDENCE.T`, `FLOOR.MATH`, `XOR`, `ISOWEEKNUM`, `GAUSS`, `PHI`,
`PDURATION`, `RRI`, and `COT` with the other trigonometric functions of Excel 2013.
`NETWORKDAYS.INTL` and `WORKDAY.INTL` become `NETWORKDAYS` and `WORKDAY` when the weekend is
Saturday and Sunday. The tests compare each of these conversions with the value of the
original function, calculated in Excel 2016.

### `MAXIFS` and `MINIFS` as array formulas

For Excel 2010 to 2016, the macro converts `MAXIFS` and `MINIFS` with `AGGREGATE`, which
Excel 2007 does not have. For Excel 2007 it writes `MAX(IF(…))` instead and enters the cell as
an array formula, as if with Ctrl+Shift+Enter, so the formula bar shows it in curly braces.

In an array formula, Excel treats every range in the formula as a list of values. If the
formula also contains another range where a single value is expected, the result could
change, so the macro reports such a cell instead of converting it. In defined names,
conditional formatting and data validation, Excel already calculates formulas this way, so
nothing changes there.

### What stays for Excel 2007

Functions without a reliable equivalent are reported, together with the version they came
with. Examples are `AGGREGATE`, `PERCENTILE.EXC`, `SHEET` and `FORMULATEXT`, and the density
forms of distributions, such as `LOGNORM.DIST` with *cumulative* FALSE.

In Excel 2007, a conditional formatting rule or a data validation rule cannot refer to another
sheet. The macro reports such rules. Rebuilding them, for example with a defined name, changes
the workbook rather than a formula, so the macro leaves that to you.

So far, the copies for Excel 2007 have been tested in Excel 2016 only, not in Excel 2007
itself.

## Optional: the same result in every country

This is a second task of the macro, separate from the conversion for older Excel versions. It
concerns any workbook that travels between computers with different regional settings, even
when all of them run Microsoft 365.

A workbook written in Sweden contains `=TEXT(F127,"ÅÅÅÅMMDD")`, which gives `20261113` there.
On a Czech computer the same formula gives `pátek1113`. Excel reads the letters inside `TEXT`
with the regional settings of the computer that calculates the formula, and the file does not
record which language the author used. Decimal separators and the default date format of
cells depend on the regional settings in the same way.

The macro performs this task when you answer **Yes** to its second question. It then rewrites
three kinds of things so that they give the same result on every computer, described in the
following sections. Answering **No** leaves all of them as they are.

### Dates written with `TEXT`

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

### Numbers written with a decimal point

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

### Dates shown in cells

A cell in Excel's default date format shows `13.11.2026`, `11/13/2026` or `2026-11-13`,
depending on the computer. The macro gives such cells the fixed format `yyyy-mm-dd`. A cell
with a custom format, such as `dd.mm.yyyy`, already looks the same everywhere, and the macro
leaves it alone.

### What this task cannot do yet

Number formats inside `TEXT`, such as `"0,00"`, are left as they are. Whether the comma is a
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
- **The same result in every country** (0.5): date formats in `TEXT`, the decimal separator
  in `SUBSTITUTE(FIXED(…))`, and cells in the system date format.
- **Formulas outside cells** (0.6): defined names, conditional formatting and data validation.
- **Excel 2007 as a target** (0.7): the macro `DowngradeTo2007`, with the functions of Excel 2010
  and 2013 and `MAXIFS` and `MINIFS` as array formulas. Currency and Accounting formats now
  stay as they were (earlier versions turned them into their US form).

Possible next steps:

- **Criteria built from a cell** in `MAXIFS` and `MINIFS`, such as `">"&D1`, which is common
  with dates.
- **`LET`**, by replacing each name with its value.
- **`XLOOKUP` over defined names**, which needs the size of each name from the workbook.
- **Number formats in `TEXT`**, with an explicit choice of the author's language.
- **An add-in** (`.xlam`) with its own button, as an alternative to the `.bas` file. This has
  low priority. A downloaded add-in must be unblocked once, and some IT policies block add-ins.
- **More Excel 2007 conversions**, for example the density forms of distributions and
  `PERCENTILE.EXC`. File features such as slicers, sparklines and new chart types stay out of
  scope.

## Development

The VBA source is kept in [`src/`](src) as plain-text `.bas` modules. One command builds and
tests everything:

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -Test -EnableVbaAccess
```

The build merges the converter modules into the release file `dist\xlsx-downgrade.bas`,
without the tests. It then builds `dist\xlsx-downgrade.xlsm` from that file and `Tests.bas`,
and runs the unit tests and the conversion of a generated sample workbook in the installed
Excel. The release file is therefore exactly the code that was tested. So far, the tests have
run in Excel 2016 only.

Importing modules needs Excel's setting *Trust access to the VBA project object model*.
`-EnableVbaAccess` turns the setting on for the build and restores the previous state
afterwards. If a build is interrupted, the next build restores the setting.

| Module | What it does |
|---|---|
| `FormulaLexer.bas` | Splits a formula into tokens, such as strings, quoted sheet names and table references. |
| `A1Ref.bas` | Reads A1 references and expands ranges into cells. |
| `FormulaRewriter.bas` | Holds the rewrite rules. It works on formula text only. |
| `Downgrade.bas` | Holds the macros you run, `DowngradeActiveWorkbook` and `DowngradeTo2007`: they make the copy, convert the formulas and write the report. |
| `Tests.bas` | Holds the unit tests, which `RunAllTestsAndShow` runs. |

## License

[MIT](LICENSE)
