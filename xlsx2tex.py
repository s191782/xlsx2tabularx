#!/usr/bin/env python3

import argparse
import numbers
import re
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

LATEX_SPECIAL_CHARS = {
	"\\": r"\textbackslash{}",
	"&": r"\&",
	"%": r"\%",
	"$": r"\$",
	"#": r"\#",
	"_": r"\_",
	"{": r"\{",
	"}": r"\}",
	"~": r"\textasciitilde{}",
	"^": r"\textasciicircum{}",
}


def escape_latex(value):
	"""Escape special LaTeX characters."""
	return "".join(
		LATEX_SPECIAL_CHARS.get(c, c) for c in str(value)
	)


def get_color(color):
	"""Convert an Excel RGB color to a LaTeX HTML color."""
	if color is None:
		return None

	if color.type == "rgb" and color.rgb:
		rgb = color.rgb[-6:]
		if re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
			return rgb.upper()

	return None


def format_to_cell_format(value, number_format):
	if value is None:
		return None

	number = Decimal(str(value))
	fmt = number_format.split(";")[0].upper()
	is_percent = "%" in fmt
	fmt = fmt.replace("%", "")

	if "E" in fmt:
		mantissa = fmt.split("E", 1)[0]
		decimals = len(mantissa.split(".", 1)[1]) if "." in mantissa else 0
		significant_digits = decimals + 1

		if number == 0:
			rounded = number
		else:
			exponent = number.copy_abs().adjusted()
			quantum = Decimal(1).scaleb(exponent - significant_digits + 1)
			rounded = number.quantize(quantum, rounding=ROUND_HALF_UP)

		result = f"{rounded:.{decimals}E}"

	else:
		decimals = len(fmt.split(".", 1)[1]) if "." in fmt else 0
		# Percent formats display the value multiplied by 100.
		places = decimals + (2 if is_percent else 0)
		quantum = Decimal(1).scaleb(-places)
		rounded = number.quantize(quantum, rounding=ROUND_HALF_UP)

		if is_percent:
			result = f"{rounded * 100:.{decimals}f}%"
		else:
			result = f"{rounded:.{decimals}f}"

	return result


def format_cell(cell, num=False):
	"""Convert an Excel cell, including basic formatting, to LaTeX."""
	if cell.value is None:
		return ""

	if num and isinstance(cell.value, numbers.Number) and not isinstance(cell.value, bool):
		value = rf"\num{{{format_to_cell_format(cell.value, cell.number_format)}}}"
	else:
		value = escape_latex(cell.value)

	font = cell.font

	if font.bold:
		value = rf"\textbf{{{value}}}"

	if font.italic:
		value = rf"\textit{{{value}}}"

	if font.underline:
		value = rf"\underline{{{value}}}"

	if font.strike:
		value = rf"\sout{{{value}}}"

	font_color = get_color(font.color)
	if font_color:
		value = (
			rf"\textcolor[HTML]{{{font_color}}}{{{value}}}"
		)

	fill_color = get_color(cell.fill.fgColor)
	if cell.fill.fill_type == "solid" and fill_color:
		value = (
			rf"\cellcolor[HTML]{{{fill_color}}}{value}"
		)

	return value


def get_merged_cells(worksheet):
	"""
	Return merged cell information.

	anchors:
		(row, col) -> (rowspan, colspan)

	covered:
		(row, col) -> anchor coordinates
	"""
	anchors = {}
	covered = {}

	for merged_range in worksheet.merged_cells.ranges:
		min_col, min_row, max_col, max_row = range_boundaries(
			str(merged_range)
		)

		rowspan = max_row - min_row + 1
		colspan = max_col - min_col + 1

		anchors[(min_row, min_col)] = (rowspan, colspan)

		for row in range(min_row, max_row + 1):
			for col in range(min_col, max_col + 1):
				if (row, col) != (min_row, min_col):
					covered[(row, col)] = (min_row, min_col)

	return anchors, covered



def format_merged_cell(cell, rowspan, colspan, num=False):
	"""Format a cell and wrap it in multirow/multicolumn if needed."""
	value = format_cell(cell, num)

	if rowspan > 1:
		value = rf"\multirow{{{rowspan}}}{{*}}{{{value}}}"

	if colspan > 1:
		value = rf"\multicolumn{{{colspan}}}{{c}}{{{value}}}"

	return value


def excel_to_tabularx(
	input_file,
	output_file,
	sheet_name=None,
	textwidth=r"\textwidth",
	header_rule=r"\midrule",
	row_rule=r"\midrule",
	num=False,
	indent="    ",
	copy_to_clipboard=False,
):
	workbook = load_workbook(input_file, data_only=True)

	worksheet = (
		workbook[sheet_name]
		if sheet_name
		else workbook.active
	)

	# Determine actual table dimensions, ignoring empty trailing cells.
	max_row = worksheet.max_row
	max_col = worksheet.max_column

	while max_row > 0 and all(
		worksheet.cell(max_row, c).value is None
		for c in range(1, max_col + 1)
	):
		max_row -= 1

	while max_col > 0 and all(
		worksheet.cell(r, max_col).value is None
		for r in range(1, max_row + 1)
	):
		max_col -= 1

	if max_row == 0 or max_col == 0:
		raise ValueError("The Excel sheet contains no data.")

	# Get merged cell information.
	anchors, covered = get_merged_cells(worksheet)

	lines = [
		rf"\begin{{tabularx}}{{{textwidth}}}{{{'X' * max_col}}}",
		indent + r"\toprule",
	]

	for row_idx in range(1, max_row + 1):
		cells = []
		col_idx = 1

		while col_idx <= max_col:
			position = (row_idx, col_idx)

			if position in anchors:
				rowspan, colspan = anchors[position]

				cell = worksheet.cell(row_idx, col_idx)

				value = format_merged_cell(
					cell,
					rowspan,
					colspan,
					num=num
				)

				cells.append(value)

				# Skip columns occupied by horizontal merge.
				col_idx += colspan
				continue

			if position in covered:
				# A cell covered by a vertical or rectangular merge.
				# Keep an empty placeholder to preserve column alignment.
				cells.append("")
				col_idx += 1
				continue

			cell = worksheet.cell(row_idx, col_idx)
			cells.append(format_cell(cell, num=num))
			col_idx += 1

		lines.append(
			indent + " & ".join(cells) + r" \\"
		)

		if row_idx == 1:
			if max_row > 1:
				lines.append(indent + header_rule)
		elif row_idx < max_row:
			lines.append(indent + row_rule)

	lines.append(indent + r"\bottomrule")
	lines.append(r"\end{tabularx}")

	output = "\n".join(lines) + "\n"

	if output_file == "-":
		sys.stdout.write(output)
	else:
		Path(output_file).write_text(output, encoding="utf-8")

	if copy_to_clipboard:
		try:
			import pyperclip
		except ImportError:
			sys.stderr.write(
				"Clipboard support requires pyperclip. "
				'Install it with: pip install ".[clipboard]"'
			)

		try:
			pyperclip.copy(output)
		except pyperclip.PyperclipException as exc:
			sys.stderr.write(f"Could not copy to clipboard: {exc}\n")



def _read_group(text, pos):
	"""Read a balanced {...} group beginning at pos; return (content, end)."""
	if pos >= len(text) or text[pos] != "{":
		raise ValueError("Expected a LaTeX brace group.")
	depth = 1
	i = pos + 1
	start = i
	while i < len(text):
		char = text[i]
		if char == "\\":
			# Escaped braces are not structural.
			i += 2
			continue
		if char == "{":
			depth += 1
		elif char == "}":
			depth -= 1
			if depth == 0:
				return text[start:i], i + 1
		i += 1
	raise ValueError("Unbalanced braces in tabularx input.")


def _read_optional_group(text, pos):
	"""Read an optional [...] group, returning (content, end) or (None, pos)."""
	if pos >= len(text) or text[pos] != "[":
		return None, pos
	depth = 1
	i = pos + 1
	start = i
	while i < len(text):
		if text[i] == "[":
			depth += 1
		elif text[i] == "]":
			depth -= 1
			if depth == 0:
				return text[start:i], i + 1
		i += 1
	return None, pos


def _split_table_rows(body):
	"""Split a tabular body at top-level &, \\\\, and row-ending commands."""
	rows = []
	row = []
	cell = []
	depth = 0
	i = 0
	while i < len(body):
		char = body[i]
		if char == "\\":
			if i + 1 < len(body) and body[i + 1] == "\\" and depth == 0:
				row.append("".join(cell).strip())
				cell = []
				rows.append(row)
				row = []
				i += 2
				# Consume optional row spacing, e.g. \\[2pt].
				_, i = _read_optional_group(body, i)
				continue
			# A command (or escaped character) is copied as-is. Escaped
			# braces must not affect the structural nesting depth.
			if i + 1 < len(body) and body[i + 1].isalpha():
				start = i
				i += 1
				while i < len(body) and body[i].isalpha():
					i += 1
				cell.append(body[start:i])
				continue
			# Preserve escaped punctuation (for example \&, \%, and \_).
			cell.append(body[i:i + 2])
			i += 2
			continue
		if char == "{":
			depth += 1
		elif char == "}":
			depth = max(0, depth - 1)
		elif char == "&" and depth == 0:
			row.append("".join(cell).strip())
			cell = []
			i += 1
			continue
		cell.append(char)
		i += 1

	tail = "".join(cell).strip()
	if tail or row:
		row.append(tail)
		rows.append(row)
	return rows


def _strip_rule_commands(body):
	"""Remove booktabs-style rule commands emitted between table rows."""
	# Rules are standalone lines in this project's output.
	return re.sub(
		r"(?m)^[ \t]*\\(?:toprule|midrule|bottomrule|hline|cmidrule|addlinespace)"
		r"(?:\s*\([^)]*\))?[^\n]*(?:\n|$)",
		"",
		body,
	)


def _decode_latex_text(value):
	"""Decode the escaped characters produced by escape_latex()."""
	replacements = {
		r"\textbackslash{}": "\\",
		r"\textasciitilde{}": "~",
		r"\textasciicircum{}": "^",
		r"\&": "&",
		r"\%": "%",
		r"\$": "$",
		r"\#": "#",
		r"\_": "_",
		r"\{": "{",
		r"\}": "}",
		r"\~": "~",
		r"\^": "^",
		r"\textless{}": "<",
		r"\textgreater{}": ">",
	}
	for latex, plain in replacements.items():
		value = value.replace(latex, plain)
	return value


def _parse_latex_cell(value):
	"""Parse generated formatting wrappers and return text, style, and spans."""
	style = {}
	rowspan = 1
	colspan = 1
	value = value.strip()

	# Ignore whitespace between nested wrappers.
	while value:
		if value.startswith(r"\cellcolor"):
			match = re.match(r"\\cellcolor(?:\[([^\]]+)\])?", value)
			if not match:
				break
			pos = match.end()
			color, pos = _read_group(value, pos)
			if (match.group(1) or "").upper() == "HTML":
				if re.fullmatch(r"[0-9A-Fa-f]{6}", color):
					style["fill"] = color.upper()
				value = value[pos:].lstrip()
				continue
			break

		if value.startswith(r"\textcolor"):
			match = re.match(r"\\textcolor(?:\[([^\]]+)\])?", value)
			if not match:
				break
			pos = match.end()
			color, pos = _read_group(value, pos)
			content, pos = _read_group(value, pos)
			if (match.group(1) or "").upper() == "HTML" and re.fullmatch(r"[0-9A-Fa-f]{6}", color):
				style["color"] = color.upper()
			value = content + value[pos:]
			continue

		command = re.match(r"\\(textbf|textit|underline|sout)\s*", value)
		if command:
			content, _end = _read_group(value, command.end())
			style[{"textbf": "bold", "textit": "italic",
				   "underline": "underline", "sout": "strike"}[command.group(1)]] = True
			value = content
			continue

		if value.startswith(r"\multirow"):
			match = re.match(r"\\multirow(?:\[[^\]]*\])?", value)
			pos = match.end()
			rows, pos = _read_group(value, pos)
			_width, pos = _read_group(value, pos)
			content, pos = _read_group(value, pos)
			try:
				rowspan = max(1, int(rows.strip()))
			except ValueError:
				rowspan = 1
			value = content + value[pos:]
			continue

		if value.startswith(r"\multicolumn"):
			pos = len(r"\multicolumn")
			columns, pos = _read_group(value, pos)
			_alignment, pos = _read_group(value, pos)
			content, pos = _read_group(value, pos)
			try:
				colspan = max(1, int(columns.strip()))
			except ValueError:
				colspan = 1
			value = content + value[pos:]
			continue

		break

	# Handle plain text and any unwrapped trailing content.
	return _decode_latex_text(value.strip()), style, rowspan, colspan


def tabularx_to_excel(input_file, output_file, sheet_name="Sheet1"):
	"""Convert a LaTeX tabularx environment into an .xlsx workbook."""
	from copy import copy

	from openpyxl import Workbook
	from openpyxl.styles import PatternFill

	latex = Path(input_file).read_text(encoding="utf-8")
	match = re.search(
		r"\\begin\s*\{\s*tabularx\s*\}\s*\{[^{}]*\}\s*\{[^{}]*\}(.*?)"
		r"\\end\s*\{\s*tabularx\s*\}",
		latex,
		re.DOTALL,
	)
	if not match:
		raise ValueError("No supported tabularx environment was found.")

	body = _strip_rule_commands(match.group(1))
	rows = _split_table_rows(body)
	if not rows:
		raise ValueError("The tabularx environment contains no rows.")

	workbook = Workbook()
	worksheet = workbook.active
	worksheet.title = sheet_name[:31]

	merge_ranges = []
	for row_index, row in enumerate(rows, start=1):
		column_index = 1
		for raw_cell in row:
			# Empty placeholders are meaningful for multirow/rectangular merges.
			if raw_cell == "":
				column_index += 1
				continue

			value, style, rowspan, colspan = _parse_latex_cell(raw_cell)
			cell = worksheet.cell(row_index, column_index, value)

			if style:
				font = copy(cell.font)
				font.bold = style.get("bold", font.bold)
				font.italic = style.get("italic", font.italic)
				font.underline = "single" if style.get("underline") else font.underline
				font.strike = style.get("strike", font.strike)
				if "color" in style:
					font.color = "FF" + style["color"]
				cell.font = font
			if "fill" in style:
				cell.fill = PatternFill(
					fill_type="solid", fgColor="FF" + style["fill"]
				)

			if rowspan > 1 or colspan > 1:
				merge_ranges.append(
					(row_index, column_index, row_index + rowspan - 1,
					 column_index + colspan - 1)
				)
			column_index += colspan

	# Merge after populating anchors; covered placeholders are discarded by Excel.
	for min_row, min_col, max_row, max_col in merge_ranges:
		worksheet.merge_cells(
			start_row=min_row, start_column=min_col,
			end_row=max_row, end_column=max_col,
		)

	workbook.save(output_file)



def main():
	parser = argparse.ArgumentParser(
		description="Convert between Excel spreadsheets and LaTeX tabularx tables."
	)

	parser.add_argument(
		"input",
		help="Input Excel file (.xlsx), or LaTeX file (.tex) with --reverse",
	)

	parser.add_argument(
		"output",
		nargs="?",
		default="-",
		help="Output file (default: stdout for forward conversion)",
	)

	parser.add_argument(
		"-c", "--copy",
		action="store_true",
		help="Copy generated LaTeX to clipboard",
	)

	parser.add_argument(
		"-w", "--textwidth",
		default=r"\textwidth",
		help=r"Table width (default: \textwidth)",
	)

	parser.add_argument(
		"--sheet",
		default=None,
		help="Worksheet name (default: active worksheet)",
	)

	parser.add_argument(
		"--header-rule",
		default=r"\midrule",
		help=r"Rule between header and second row (default: \midrule)",
	)

	parser.add_argument(
		"--row-rule",
		default=r"\midrule",
		help=r"Rule between other rows (default: \midrule)",
	)

	parser.add_argument(
		"--num",
		action="store_true",
		help="Wrap numeric cell values in \\num{} (requires siunitx)",
	)

	parser.add_argument(
		"-i", "--indent",
		default="    ",
		help=r"Indentation string (default: four spaces; use '\t' for a tab)",
	)

	parser.add_argument(
		"-r", "--reverse",
		action="store_true",
		help="Convert LaTeX tabularx to an Excel workbook (.xlsx)",
	)

	parser.add_argument(
		"--sheet-name",
		default="Sheet1",
		help="Worksheet name for reverse conversion (default: Sheet1)",
	)

	args = parser.parse_args()

	if args.reverse:
		if args.output == "-":
			parser.error("Reverse conversion requires an output .xlsx filename.")
		if args.copy:
			parser.error("--copy is only available for Excel-to-LaTeX conversion.")
		tabularx_to_excel(
			input_file=args.input,
			output_file=args.output,
			sheet_name=args.sheet_name,
		)
		return

	# Allow escaped tab and newline characters in the argument.
	indent = (
		args.indent
		.replace(r"\t", "\t")
		.replace(r"\n", "\n")
	)

	excel_to_tabularx(
		input_file=args.input,
		output_file=args.output,
		sheet_name=args.sheet,
		textwidth=args.textwidth,
		header_rule=args.header_rule,
		row_rule=args.row_rule,
		num=args.num,
		indent=indent,
		copy_to_clipboard=args.copy,
	)


if __name__ == "__main__":
	main()
