/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";
(function(window, undefined)
{
	// Euro-Office extension: keeps a table's calculated-column formula
	// (TableColumn.CalculatedColumnFormula, read from xlsx calculatedColumnFormula)
	// valid through structural edits, so saving writes back a formula that still
	// names the right columns. Upstream stores only the string, which nothing
	// updates on structural edits; upstream disabled the reader after files were
	// corrupted by inserting and deleting table columns.
	//
	// Everything here wraps upstream prototype methods so upstream files stay
	// untouched; the string stays the field the writer saves. Beside it each
	// column holds a parsed copy that listens to dependency changes:
	// - while that copy is valid, the string is its assembled text;
	// - while it holds #REF!, the string is null, so a broken reference is never
	//   saved, but the parsed copy stays, so an undo that reaches it restores it.
	//
	// The engine doesn't keep the string right through every edit (replacing the
	// column's formulas, undoing a shift, moving or pasting the table), so the
	// writer only writes it while a data cell of the column holds that formula.
	// Otherwise it is left out, which is what happens without this file.

	var PARSED_FIELD = "parsedCalculatedColumnFormula";
	var WRAPPED_MARK = "euroOfficeCalculatedColumnFormula";

	var installed = [];
	var missing = [];

	function hasBrokenReference(parsed) {
		var cElementType = AscCommonExcel.cElementType;
		var cErrorType = AscCommonExcel.cErrorType;
		for (var i = 0; i < parsed.outStack.length; ++i) {
			var elem = parsed.outStack[i];
			if (elem && elem.type === cElementType.error && elem.errorType === cErrorType.bad_reference) {
				return true;
			}
		}
		return false;
	}

	/**
	 * Parent of a column's parsed calculated-column formula. Kept apart from
	 * TableColumn so upstream's TableColumn.onFormulaEvent stays as it is.
	 * @constructor
	 */
	function CalculatedColumnFormulaParent(column) {
		this.column = column;
	}
	CalculatedColumnFormulaParent.prototype.onFormulaEvent = function (type, eventData) {
		if (AscCommon.c_oNotifyParentType.ChangeFormula === type && eventData) {
			this.column.CalculatedColumnFormula = hasBrokenReference(eventData.formula) ? null : eventData.assemble;
		}
	};

	// The file holds A1 text whatever the user's R1C1 setting. Upstream's
	// executeInR1C1Mode doesn't restore the mode when its callback throws.
	function inA1(fn) {
		var mode = AscCommonExcel.g_R1C1Mode;
		AscCommonExcel.g_R1C1Mode = false;
		try {
			return fn();
		} finally {
			AscCommonExcel.g_R1C1Mode = mode;
		}
	}

	function parseA1(parsed, opt_tablesMap) {
		return inA1(function () {
			return parsed.parse(undefined, undefined, undefined, undefined, undefined, opt_tablesMap);
		});
	}

	function getParsed(column) {
		return column[PARSED_FIELD] || null;
	}

	function setParsed(column, text, ws, buildDep) {
		var old = getParsed(column);
		if (old) {
			old.removeDependencies();
		}
		if (!text) {
			column[PARSED_FIELD] = null;
			return;
		}
		var parsed = new AscCommonExcel.parserFormula(text, new CalculatedColumnFormulaParent(column), ws);
		column[PARSED_FIELD] = parsed;
		if (buildDep && parseA1(parsed)) {
			parsed.buildDependencies();
		}
	}

	// A formula the parser throws on must not stop an open or an edit: drop the
	// parsed copy and leave the saved string as it is.
	function keepAsText(column, e) {
		var parsed = getParsed(column);
		column[PARSED_FIELD] = null;
		if (parsed && parsed.isInDependencies) {
			parsed.removeDependencies();
		}
		console.error("Euro-Office: calculated-column formula kept as text, it could not be parsed: " + e);
	}

	// The text to carry over: the parsed copy's, which survives while the saved
	// string is null for a broken reference.
	function getText(column) {
		var parsed = getParsed(column);
		return parsed ? inA1(function () {
			return parsed.getFormula();
		}) : column.CalculatedColumnFormula;
	}

	function wrap(proto, protoName, name, makeWrapper) {
		var original = proto && proto[name];
		var fullName = protoName + ".prototype." + name;
		if ("function" !== typeof original) {
			missing.push(fullName);
			return;
		}
		var wrapper = makeWrapper(original);
		wrapper[WRAPPED_MARK] = true;
		proto[name] = wrapper;
		installed.push(fullName);
	}

	var Workbook = AscCommonExcel.Workbook;
	var TablePart = AscCommonExcel.TablePart;
	var TableColumn = AscCommonExcel.TableColumn;

	// Gives every column that has a calculated-column formula from the file a
	// parsed copy; columns that already have one are left alone.
	function attachToWorkbook(wb, buildDep) {
		wb.forEach(function (ws) {
			for (var i = 0; i < ws.TableParts.length; ++i) {
				var columns = ws.TableParts[i].TableColumns;
				for (var j = 0; j < columns.length; ++j) {
					if (columns[j].CalculatedColumnFormula && !getParsed(columns[j])) {
						try {
							setParsed(columns[j], columns[j].CalculatedColumnFormula, ws, buildDep);
						} catch (e) {
							keepAsText(columns[j], e);
						}
					}
				}
			}
		});
	}

	// Open, including the co-editing snapshot.
	wrap(Workbook && Workbook.prototype, "Workbook", "init", function (original) {
		return function (oReadResult, bNoBuildDep) {
			var res = original.apply(this, arguments);
			attachToWorkbook(this, !bNoBuildDep);
			return res;
		};
	});

	function renameCopied(column, text, ws, renameParams) {
		var source = getParsed(column) || new AscCommonExcel.parserFormula(text, new CalculatedColumnFormulaParent(column), ws);
		// History data names the table it was copied from, which may not exist
		// here: map it to the new table while parsing. A reference that still
		// doesn't resolve would come back as #REF!: keep the text instead.
		if (parseA1(source, renameParams && renameParams.tableNameMap) && !hasBrokenReference(source)) {
			source.renameSheetCopy(renameParams);
			text = inA1(function () {
				return source.assemble(true);
			});
		}
		source.removeDependencies();
		setParsed(column, text, ws, true);
		column.CalculatedColumnFormula = hasBrokenReference(getParsed(column)) ? null : text;
	}

	// Copy sheet, paste and move table; also tables rebuilt from history
	// (UndoRedoData_AutoFilter.tablePart), which arrive with only the string.
	wrap(TableColumn && TableColumn.prototype, "TableColumn", "renameSheetCopy", function (original) {
		return function (ws, renameParams) {
			var res = original.apply(this, arguments);
			var text = getText(this);
			if (text) {
				try {
					renameCopied(this, text, ws, renameParams);
				} catch (e) {
					keepAsText(this, e);
				}
			}
			return res;
		};
	});

	wrap(TableColumn && TableColumn.prototype, "TableColumn", "clone", function (original) {
		return function () {
			var res = original.apply(this, arguments);
			var parsed = getParsed(this);
			if (parsed) {
				setParsed(res, parsed.getFormula(), parsed.ws, false);
			}
			return res;
		};
	});

	wrap(TableColumn && TableColumn.prototype, "TableColumn", "buildDependencies", function (original) {
		return function () {
			var res = original.apply(this, arguments);
			var parsed = getParsed(this);
			if (parsed) {
				try {
					if (parseA1(parsed)) {
						parsed.buildDependencies();
					}
				} catch (e) {
					keepAsText(this, e);
				}
			}
			return res;
		};
	});

	// Not TableColumn.removeDependencies: applyTotalRowFormula calls that without
	// always rebuilding, which would leave the calculated-column formula deaf to
	// later edits.
	wrap(TablePart && TablePart.prototype, "TablePart", "removeDependencies", function (original) {
		return function (opt_cols) {
			var res = original.apply(this, arguments);
			var columns = opt_cols || this.TableColumns;
			for (var i = 0; i < columns.length; ++i) {
				var parsed = getParsed(columns[i]);
				if (parsed) {
					parsed.removeDependencies();
				}
			}
			return res;
		};
	});

	wrap(TableColumn && TableColumn.prototype, "TableColumn", "getAllFormulas", function (original) {
		return function (formulas) {
			var res = original.apply(this, arguments);
			var parsed = getParsed(this);
			if (parsed) {
				formulas.push(parsed);
			}
			return res;
		};
	});

	wrap(TableColumn && TableColumn.prototype, "TableColumn", "forEachFormula", function (original) {
		return function (callback) {
			var res = original.apply(this, arguments);
			var parsed = getParsed(this);
			if (parsed) {
				callback(parsed);
			}
			return res;
		};
	});

	// Upstream nulls CalculatedColumnFormula when the totals cell changes, though
	// the totals cell and the column's formula are separate settings.
	wrap(TableColumn && TableColumn.prototype, "TableColumn", "cleanTotalsData", function (original) {
		return function () {
			var calculatedColumnFormula = this.CalculatedColumnFormula;
			var res = original.apply(this, arguments);
			this.CalculatedColumnFormula = calculatedColumnFormula;
			return res;
		};
	});

	// A formula cell's text, or null. Array formulas don't count: the array flag
	// of a definition is lost in conversion, so it would be saved as a normal one.
	// Nor do cells whose formula the writer withholds from this user's copy.
	function getCellFormula(ws, row, col) {
		var text = null;
		ws._getCellNoEmpty(row, col, function (cell) {
			if (cell && cell.isFormula() && !cell.getFormulaParsed().getArrayFormulaRef() &&
				!(ws.workbook.checkProtectedValue && ws.isUserProtectedRangesIntersectionCell(cell, null, null, Asc.c_oSerUserProtectedRangeType.View))) {
				text = cell.getFormula();
			}
		});
		return text;
	}

	function parseDetached(text, ws) {
		var parsed = new AscCommonExcel.parserFormula(text, null, ws);
		return parsed.parse() ? parsed : null;
	}

	// Whether some data cell of the column holds the definition's formula, its
	// relative references read from the first data row.
	function isHeldByColumn(ws, table, columnIndex, text) {
		var firstRow = table.Ref.r1 + (table.isHeaderRow() ? 1 : 0);
		var lastRow = table.Ref.r2 - (table.isTotalsRow() ? 1 : 0);
		var col = table.Ref.c1 + columnIndex;
		// A table's range can be far taller than its data.
		var data = ws.getColDataNoEmpty(col);
		if (!data) {
			return false;
		}
		lastRow = Math.min(lastRow, data.getMaxIndex());
		var definition = parseDetached(text, ws);
		for (var row = firstRow; row <= lastRow; ++row) {
			var formula = getCellFormula(ws, row, col);
			if (null === formula) {
				continue;
			}
			if (!definition) {
				if (formula === text) {
					return true;
				}
				continue;
			}
			var atRow = definition.clone();
			atRow.changeOffset(new AscCommon.CellBase(row - firstRow, 0));
			var expected = atRow.assemble(true);
			if (formula === expected) {
				return true;
			}
			// Same formula, spelled differently in the file.
			var cellParsed = parseDetached(formula, ws);
			if (cellParsed && cellParsed.assemble(true) === expected) {
				return true;
			}
		}
		return false;
	}

	// Takes the definitions no cell holds off the model for the length of a write,
	// noting each in withheld so it can be put back. Looks only at the sheets and
	// tables the writer is going to write: a copy takes the selection, not the book.
	function withholdUnheld(writer, withheld) {
		var isCopyPaste = writer.isCopyPaste;
		writer.wb.forEach(function (ws) {
			ws.TableParts.forEach(function (table) {
				if (isCopyPaste && (ws.bExcludeHiddenRows || !isCopyPaste.isIntersect(table.Ref))) {
					return;
				}
				table.TableColumns.forEach(function (column, columnIndex) {
					var text = column.CalculatedColumnFormula;
					if (!text) {
						return;
					}
					var held = false;
					try {
						held = isHeldByColumn(ws, table, columnIndex, text);
					} catch (e) {
						console.error("Euro-Office: calculated-column formula not written, it could not be checked: " + e);
					}
					if (!held) {
						withheld.push({column: column, text: text});
						column.CalculatedColumnFormula = null;
					}
				});
			});
		}, isCopyPaste, writer.InitSaveManager.writeOnlySelectedTabs);
	}

	// The writer's methods are assigned in its constructor, so the constructor is
	// what has to be wrapped. Every caller reaches it through AscCommonExcel.
	var FileWriter = AscCommonExcel.BinaryFileWriter;
	if ("function" === typeof FileWriter) {
		var CheckedFileWriter = function () {
			FileWriter.apply(this, arguments);
			var writeMainTable = this.WriteMainTable;
			// Called by Write with R1C1 mode off.
			this.WriteMainTable = function () {
				var withheld = [];
				try {
					withholdUnheld(this, withheld);
					return writeMainTable.apply(this, arguments);
				} finally {
					withheld.forEach(function (entry) {
						entry.column.CalculatedColumnFormula = entry.text;
					});
				}
			};
		};
		CheckedFileWriter.prototype = FileWriter.prototype;
		CheckedFileWriter[WRAPPED_MARK] = true;
		window["AscCommonExcel"]["BinaryFileWriter"] = window["AscCommonExcel"].BinaryFileWriter = CheckedFileWriter;
		installed.push("BinaryFileWriter");
	} else {
		missing.push("BinaryFileWriter");
	}

	if (missing.length) {
		// Don't throw: the editor must still load. A unit test fails on this.
		console.error("Euro-Office: calculated-column formulas will not be kept, missing upstream methods: " + missing.join(", "));
	}

	var hooks = {
		installed: installed,
		missing: missing,
		wrappedMark: WRAPPED_MARK,
		parsedField: PARSED_FIELD,
		getParsed: getParsed,
		attachToWorkbook: attachToWorkbook
	};
	window["AscCommonExcel"]["calculatedColumnFormulaHooks"] = window["AscCommonExcel"].calculatedColumnFormulaHooks = hooks;
})(window);
