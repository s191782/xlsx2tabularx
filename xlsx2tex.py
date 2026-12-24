#!/usr/bin/env python3

import argparse
import re
import sys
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


def format_cell(cell):
	"""Convert an Excel cell, including basic formatting, to LaTeX."""
	if cell.value is None:
		return ""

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


def format_merged_cell(cell, rowspan, colspan):
	"""Format a cell and wrap it in multirow/multicolumn if needed."""
	value = format_cell(cell)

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
			cells.append(format_cell(cell))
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


def main():
	parser = argparse.ArgumentParser(
		description="Convert an Excel table to LaTeX tabularx."
	)

	parser.add_argument(
		"input",
		help="Input Excel file (.xlsx)",
	)

	parser.add_argument(
		"output",
		nargs="?",
		default="-",
		help="Output LaTeX file (default: stdout; use '-' for stdout)",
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
		"-i", "--indent",
		default="    ",
		help=r"Indentation string (default: four spaces; use '\t' for a tab)",
	)

	args = parser.parse_args()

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
		indent=indent,
		copy_to_clipboard=args.copy,
	)


if __name__ == "__main__":
	main()
