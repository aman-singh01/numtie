# numtie

Check that the numbers in Word and PowerPoint files still match the spreadsheet they came from.

You copy a figure from Excel into a report. The data changes. The report does not. numtie reads the
`.xlsx`, `.docx` and `.pptx` files and fails when a figure you listed no longer matches its cell.
It runs on your machine and sends nothing anywhere.

## Try it

```
pip install .
python example/make_example.py
numtie example/numtie.toml
```

The example deck has one out-of-date figure on purpose:

```
ok    revenue  [report.docx, paragraph 2]  says $1.24m, Summary!B2 is 1240000
ok    growth  [report.docx, paragraph 2]  says 8.3%, Summary!B3 is 0.083
FAIL  orders  [deck.pptx, slide 1]  says 3,900, Summary!B4 is 4200

2 passed, 1 failed
```

## List your figures

Each `[[figure]]` ties one cell to one place in a document. Paths are relative to the config file.
Your documents are not modified.

```toml
workbook = "data.xlsx"

[[figure]]
cell = "Summary!B2"
file = "report.docx"
text = "Revenue reached {},"      # the sentence, with {} where the number is

[[figure]]
cell = "Summary!B4"
file = "deck.pptx"
row = "Orders"                    # first column of a table
column = "This quarter"           # header row of the same table
```

Put `{}` where the whole number goes, including `%`, `$` or `m`.

## How numbers are compared

The cell is compared at the precision the document shows: `$1.24m` accepts 1,235,000 to 1,245,000,
and `8.3%` accepts a cell from 0.0825 to 0.0835. It understands thousands separators (including
Indian grouping), `%`, `percent`, `k`, `m`, `bn`, `tn`, `lakh`, `crore`, the words thousand, million,
billion and trillion, and accounting negatives such as `(1,200)`.

numtie would rather fail than guess. With `text = "Total: {}"`, it will not read `200` out of
`200x`, `200-250` or `200 000`. A figure that cannot be found is a failure, so rewording a sentence
never passes silently. Text is matched ignoring case, extra spaces and curly quotes.

It reads Word body text, tables, text boxes, headers and footers, with tracked changes treated as
accepted, and PowerPoint text boxes, tables and grouped shapes.

Exit code: `0` all match, `1` a mismatch or missing figure, `2` a setup error.

Add `--json` for machine-readable results.

## In GitHub Actions

```yaml
- uses: actions/checkout@v4
- uses: aman-singh01/numtie@main
  with:
    config: numtie.toml
```

## What it does not check

- Numbers you have not listed.
- Charts, images, SmartArt, footnotes, comments, and speaker notes.
- Words used as numbers ("a third"), ranges and dates.
- Formulas: numtie reads the result Excel last saved, so save the workbook in Excel first.

## Other tools

If you only need PowerPoint, look at [tickmark](https://github.com/santharhtut007007-sudo/tickmark)
and [NumCheck](https://github.com/wxgmin/numcheck), which find a number's source for you. numtie
covers Word as well, and checks only what you list, so there is no guessing.
