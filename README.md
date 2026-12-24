# xlsx2tex

A lightweight Python utility that converts Excel spreadsheets (`.xlsx`) into LaTeX `tabularx` tables while preserving common cell formatting and handling merged cells.

The generated LaTeX uses `X` columns by default, configurable table width, indentation, and horizontal rules. Output can be written to a file, printed to stdout, or copied to the clipboard.

## Features

- **Excel to LaTeX:** Converts Excel worksheets into LaTeX `tabularx` environments.
- **LaTeX to Excel:** Converts supported `tabularx` environments back into `.xlsx` workbooks with common formatting and merged cells.
- **Formatting preservation:** Supports bold, italic, underline, strikethrough, font colors, and cell background colors.
- **Merged cells:**
  - Horizontal merges are converted to `\multicolumn`.
  - Vertical merges are converted to `\multirow`.
  - Rectangular merges combine both commands.
- **Configurable table width:** Defaults to `\textwidth`.
- **Configurable rules:** Customize the rules below the header and between subsequent rows.
- **Configurable indentation:** Supports spaces, tabs, and arbitrary indentation strings.
- **Worksheet selection:** Select a specific worksheet by name.
- **LaTeX escaping:** Automatically escapes special LaTeX characters in cell contents.
- **Number formatting:** Optionally wraps numeric cell values in `\num{...}` with `--num` (requires `siunitx`).
- **Flexible output:** Write to a file or stdout.
- **Clipboard support:** Optionally copy generated LaTeX directly to the clipboard.
- **Empty trailing cells:** Ignores completely empty trailing rows and columns.

## Requirements

- Python 3.8 or newer
- `openpyxl`
- `pyperclip` (only required for clipboard functionality)

Install the dependencies:

```bash
pip install openpyxl pyperclip
```

## Installation

Clone the repository:

```bash
git clone https://github.com/s191782/xlsx2tabularx.git
cd xlsx2tabularx
```

The script is called `xlsx2tex.py`.

Optionally make it executable on Linux/macOS:

```bash
chmod +x xlsx2tex.py
```

## Usage

The basic syntax is:

```bash
python xlsx2tex.py INPUT.xlsx [OUTPUT.tex] [OPTIONS]

# Reverse conversion
python xlsx2tex.py INPUT.tex OUTPUT.xlsx --reverse
```

For example:

```bash
python xlsx2tex.py data.xlsx table.tex
```

If no output file is specified, the generated LaTeX is written to stdout.

```bash
python xlsx2tex.py data.xlsx
```

### Command-line arguments

| Argument | Description | Default |
|---|---|---|
| `input` | Input Excel file (`.xlsx`), or LaTeX file (`.tex`) with `--reverse` | Required |
| `output` | Output LaTeX file (`.tex`); use `-` for stdout | `-` (stdout) |
| `-w`, `--textwidth` | Width of the table | `\textwidth` |
| `--sheet` | Worksheet name to convert | Active worksheet |
| `--header-rule` | Rule after the first row (header) | `\midrule` |
| `--row-rule` | Rule between subsequent rows | `\midrule` |
| `-i`, `--indent` | Indentation string | Four spaces |
| `-c`, `--copy` | Copy generated LaTeX to clipboard (forward conversion only) | Disabled |
| `--num` | Wrap numeric cell values in `\num{...}` during Excel-to-LaTeX conversion (requires `siunitx`) | Disabled |
| `-r`, `--reverse` | Convert LaTeX `tabularx` to Excel (`.xlsx`) | Disabled |
| `--sheet-name` | Worksheet name in reverse conversion | `Sheet1` |

## Output options

### Write to a file

```bash
python xlsx2tex.py data.xlsx table.tex
```

### Write to stdout

Stdout is the default when no output file is specified:

```bash
python xlsx2tex.py data.xlsx
```

You can also specify `-` explicitly:

```bash
python xlsx2tex.py data.xlsx -
```

This makes it possible to use the script in command pipelines:

```bash
python xlsx2tex.py data.xlsx | less
```

Or redirect the output:

```bash
python xlsx2tex.py data.xlsx > table.tex
```

### Copy to clipboard

Use `-c` or `--copy` to copy the generated LaTeX to the clipboard:

```bash
python xlsx2tex.py data.xlsx -c
```

Clipboard copying can also be combined with file output:

```bash
python xlsx2tex.py data.xlsx table.tex --copy
```

Or stdout:

```bash
python xlsx2tex.py data.xlsx - --copy
```

Clipboard support requires `pyperclip` and an available clipboard mechanism on the operating system.

## Configuration

### Table width

The default table width is `\textwidth`.

Specify a custom width using `-w` or `--textwidth`:

```bash
python xlsx2tex.py data.xlsx table.tex -w 0.9\textwidth
```

Other examples:

```bash
-w \linewidth
-w 15cm
-w 0.8\textwidth
```

### Numeric values (`--num`)

By default, numeric cell values are emitted as ordinary LaTeX text. Use `--num`
to wrap numeric values in `\num{...}` using the `siunitx` package:

```bash
python xlsx2tex.py data.xlsx table.tex --num
```

For example, a numeric cell containing `1234.5` is emitted as `\num{1234.5}`.
The option is disabled by default, so existing output is unchanged unless
`--num` is specified. Text cells and boolean values are not wrapped.

Add the following to your LaTeX preamble when using this option:

```latex
\usepackage{siunitx}
```

This option applies to Excel-to-LaTeX conversion only; it does not change the
reverse LaTeX-to-Excel conversion.

### Worksheet selection

By default, the active worksheet is converted.

Select another worksheet using `--sheet`:

```bash
python xlsx2tex.py data.xlsx table.tex --sheet "Results"
```

### Horizontal rules

Both the header rule and the row rule default to `\midrule`.

They can be customized independently:

```bash
python xlsx2tex.py data.xlsx table.tex \
    --header-rule '\specialheader' \
    --row-rule '\specialrow'
```

For example, you can use `\cmidrule` or custom commands defined in your LaTeX preamble.

### Indentation

The default indentation is four spaces.

Use `-i` or `--indent` to specify another indentation string.

**Four spaces (default):**

```bash
python xlsx2tex.py data.xlsx table.tex
```

**Tab:**

```bash
python xlsx2tex.py data.xlsx table.tex -i '\t'
```

**Two spaces:**

```bash
python xlsx2tex.py data.xlsx table.tex -i '  '
```

**Custom indentation:**

```bash
python xlsx2tex.py data.xlsx table.tex -i '....'
```

The escaped sequences `\t` and `\n` are interpreted as tab and newline characters.


### Reverse conversion: LaTeX to Excel

Use `--reverse` (or `-r`) to convert a supported `tabularx` environment into an Excel workbook:

```bash
python xlsx2tex.py table.tex table.xlsx --reverse
```

The reverse converter recognizes the formatting commands emitted by this project:
`\\textbf`, `\\textit`, `\\underline`, `\\sout`, `\\textcolor[HTML]`,
and `\\cellcolor[HTML]`. It also reconstructs `\\multicolumn` and
`\\multirow` merges and ignores common horizontal rules (`\\toprule`,
`\\midrule`, `\\bottomrule`, and `\\hline`).

Use `--sheet-name` to choose the worksheet name:

```bash
python xlsx2tex.py table.tex table.xlsx --reverse --sheet-name "Results"
```

Reverse conversion is intended for the `tabularx` syntax generated by this
utility and compatible straightforward tables; it is not a full LaTeX interpreter.
Unknown LaTeX macros are retained as literal cell text. Borders, column widths,
row heights, formulas, and advanced LaTeX constructs are not reconstructed.

## Formatting support

The converter attempts to preserve the following Excel cell formatting:

| Excel formatting | Generated LaTeX |
|---|---|
| Bold | `\textbf{...}` |
| Italic | `\textit{...}` |
| Underline | `\underline{...}` |
| Strikethrough | `\sout{...}` |
| Font color | `\textcolor[HTML]{RRGGBB}{...}` |
| Solid background color | `\cellcolor[HTML]{RRGGBB}...` |

Formatting can be combined.

For example, a bold cell with a red font becomes:

```latex
\textcolor[HTML]{FF0000}{\textbf{Example}}
```

LaTeX special characters in cell contents are escaped automatically:

| Character | LaTeX representation |
|---|---|
| `\` | `\textbackslash{}` |
| `&` | `\&` |
| `%` | `\%` |
| `$` | `\$` |
| `#` | `\#` |
| `_` | `\_` |
| `{` | `\{` |
| `}` | `\}` |
| `~` | `\textasciitilde{}` |
| `^` | `\textasciicircum{}` |

## Merged cells

Merged Excel cells are translated into corresponding LaTeX commands.

### Horizontal merging

An Excel cell merged across three columns:

```latex
\multicolumn{3}{c}{Merged header} & Other column \\
```

The merged content is centered using the `c` alignment specifier.

### Vertical merging

An Excel cell merged across three rows:

```latex
\multirow{3}{*}{Merged cell} & A \\
                            & B \\
                            & C \\
```

Cells covered by the merge are left empty to maintain the table structure.

### Rectangular merging

Cells merged across multiple rows and columns use both commands:

```latex
\multicolumn{2}{c}{\multirow{3}{*}{Merged cell}}
```

## LaTeX dependencies

Add the following packages to your LaTeX document preamble:

```latex
\usepackage{tabularx}
\usepackage{booktabs}
\usepackage{multirow}
\usepackage[table]{xcolor}
\usepackage[normalem]{ulem}
```

| Package | Purpose |
|---|---|
| `tabularx` | Flexible-width tables using `X` columns |
| `booktabs` | Professional horizontal rules |
| `multirow` | Vertically merged cells |
| `xcolor` | Font and cell background colors |
| `ulem` | Strikethrough formatting |

## Example

Consider an Excel table with four columns, where one header cell is bold.

The generated LaTeX looks like:

```latex
\begin{tabularx}{\textwidth}{XXXX}
    \toprule
    a & \textbf{b} & c & d \\
    \midrule
    a & b & c & d \\
    \midrule
    a & b & c & d \\
    \midrule
    a & b & c & d \\
    \bottomrule
\end{tabularx}
```

## Limitations and notes

- The input must be an `.xlsx` file.
- The table is assumed to start at cell `A1`.
- The active worksheet is converted unless `--sheet` is specified.
- Only common cell-level formatting is preserved. Borders, font sizes, font families, text alignment, conditional formatting, and other advanced Excel formatting are not currently converted.
- Only RGB font and fill colors are supported. Theme and indexed colors are ignored.
- Merged-cell formatting is taken from the top-left cell of each merged range.
- Excel column widths and row heights are not reproduced.
- Formulas are read using `data_only=True`, meaning cached formula results are used instead of formula expressions. Excel must have calculated and saved those results for them to be available.
- Every column uses `X` alignment by default. For merged cells, `\multicolumn` overrides the alignment of the corresponding columns.
- Complex merged-cell layouts may require manual LaTeX adjustments.
