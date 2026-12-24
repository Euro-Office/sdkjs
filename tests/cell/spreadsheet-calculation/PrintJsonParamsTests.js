/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// asc_nativePrint with json params (x2t conversions to PDF): the page options it hands to printing, and the
// pages it lays out. Text measuring (and page layout where only the page options count) is stubbed out, so
// these tests need no fonts.
$(function () {

	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype._loadFonts = function (fonts, callback) {
		callback();
	};
	AscCommonExcel.WorkbookView.prototype._calcMaxDigitWidth = function () {
	};
	AscCommonExcel.WorkbookView.prototype._init = function () {
	};
	AscCommonExcel.WorkbookView.prototype._onWSSelectionChanged = function () {
	};
	AscCommonExcel.WorkbookView.prototype.showWorksheet = function () {
	};
	AscCommonExcel.WorksheetView.prototype._init = function () {
	};
	AscCommonExcel.WorksheetView.prototype.draw = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareDrawingObjects = function () {
	};
	AscCommonExcel.WorksheetView.prototype._reinitializeScroll = function () {
	};
	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	Asc.ReadDefTableStyles = function () {
	};

	let api = new Asc.spreadsheet_api({
		'id-view': 'editor_sdk'
	});
	api.FontLoader = {
		LoadDocumentFonts: function () {
		}
	};
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();
	api._onEndLoadSdk();
	api.isOpenOOXInBrowser = false;
	api.OpenDocumentFromBin(null, AscCommon.getEmpty());
	api.initCollaborativeEditing({});
	api.wb = new AscCommonExcel.WorkbookView(api.wbModel, api.controller, api.handlers, api.HtmlElement,
		api.topLineEditorElement, api, api.collaborativeEditing, api.fontRenderingMode);
	api.wbModel.handlers.add("getSelectionState", function () {
		return null;
	});

	// Runs asc_nativePrint without laying out or drawing pages; returns the page setup it would
	// print the first sheet with.
	function printedPageSetup(options) {
		let calcPagesPrint = api.wb.calcPagesPrint;
		let printSheets = api.wb.printSheets;
		let executeWithoutPreview = api.wb.executeWithoutPreview;
		let adjustPrint = null;
		api.wb.calcPagesPrint = function (adjust) {
			adjustPrint = adjust;
			return {arrPages: []};
		};
		api.wb.printSheets = function () {
			return {DocumentRenderer: {Memory: null}};
		};
		api.wb.executeWithoutPreview = function (runFunction) {
			runFunction();
		};
		try {
			api.asc_nativePrint(undefined, undefined, options);
		} finally {
			api.wb.calcPagesPrint = calcPagesPrint;
			api.wb.printSheets = printSheets;
			api.wb.executeWithoutPreview = executeWithoutPreview;
			api.wb.setPrintOptionsJson(null);
		}
		let pageOptions = adjustPrint && adjustPrint.asc_getPageOptionsMap();
		return pageOptions && pageOptions[0] ? pageOptions[0].asc_getPageSetup() : null;
	}

	QUnit.module("Print json params");

	QUnit.test("A sheet without fit to page keeps its scale", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let pageSetup = ws.PagePrintOptions.pageSetup;
		// As read from a file without fitToPage: the fit values keep their default 1.
		ws.setFitToPage(false);
		pageSetup.fitToWidth = 1;
		pageSetup.fitToHeight = 1;
		pageSetup.scale = 80;

		let printed = printedPageSetup({"spreadsheetLayout": {"ignorePrintArea": false}, "adjustOptions": {"printType": 1}});
		assert.ok(printed, "the sheet has page options");
		assert.strictEqual(printed.asc_getFitToWidth(), 0, "not fitted to a page width");
		assert.strictEqual(printed.asc_getFitToHeight(), 0, "not fitted to a page height");
		assert.strictEqual(printed.asc_getScale(), 80, "the sheet's scale");
	});

	QUnit.test("A sheet with fit to page stays fitted", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let pageSetup = ws.PagePrintOptions.pageSetup;
		ws.setFitToPage(true);
		pageSetup.fitToWidth = 1;
		pageSetup.fitToHeight = 0;

		let printed = printedPageSetup({"spreadsheetLayout": {"ignorePrintArea": false}, "adjustOptions": {"printType": 1}});
		assert.strictEqual(printed.asc_getFitToWidth(), 1, "fitted to one page width");
		assert.strictEqual(printed.asc_getFitToHeight(), 0, "any number of pages high");
	});

	QUnit.test("Fit values in the json params win", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		ws.setFitToPage(false);
		ws.PagePrintOptions.pageSetup.fitToWidth = 1;
		ws.PagePrintOptions.pageSetup.fitToHeight = 1;

		let printed = printedPageSetup({"spreadsheetLayout": {"fitToWidth": 2, "fitToHeight": 3}, "adjustOptions": {"printType": 1}});
		assert.strictEqual(printed.asc_getFitToWidth(), 2, "two pages wide");
		assert.strictEqual(printed.asc_getFitToHeight(), 3, "three pages high");

		printed = printedPageSetup({"spreadsheetLayout": {"fitToWidth": 0, "fitToHeight": 0, "scale": 100}, "adjustOptions": {"printType": 1}});
		assert.strictEqual(printed.asc_getFitToWidth(), 0, "scale in the json params: not fitted");
	});

	QUnit.module("Print pages of a sheet with automatic row heights");

	QUnit.test("Rows with an automatic height are measured before the pages are laid out", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let wsView = api.wb.getWorksheet(0);
		let pageSetup = ws.PagePrintOptions.pageSetup;
		let oldFitToPage = !!(ws.sheetPr && ws.sheetPr.FitToPage), oldScale = pageSetup.scale;
		// 1100 rows of wrapped text, more than one 1000-row measuring step. This view cannot measure text, so
		// measuring is replaced: a row is 20 px high until its text is measured and 60 px after, the way a row
		// with wrapped text and an automatic height grows once its text is measured. Columns are 64 px wide, and
		// the zoom is 1 (this view has no drawing context to ask).
		let rowCount = 1100, unmeasuredHeight = 20, measuredHeight = 60;
		let measured = [], readBeforeMeasured = 0;
		let heightOf = function (row) {
			return row < rowCount && measured[row] ? measuredHeight : unmeasuredHeight;
		};
		let stubs = {
			_prepareCellTextMetricsCache: function (range) {
				for (let r = range.r1; r <= Math.min(range.r2, rowCount - 1); ++r) {
					measured[r] = true;
				}
			},
			_getRowHeight: heightOf,
			_getHeightForPrint: function (row) {
				if (row < rowCount && !measured[row]) {
					++readBeforeMeasured;
				}
				return heightOf(row);
			},
			_getColumnWidth: function () {
				return 64;
			},
			_getWidthForPrint: function () {
				return 64;
			},
			getZoom: function () {
				return 1;
			}
		};
		try {
			ws.setFitToPage(false);
			pageSetup.scale = 100;
			let text = "a text that is longer than the column and wraps to several lines";
			for (let r = 0; r < rowCount; ++r) {
				ws.getRange3(r, 0, r, 0).setValue(text + " " + r);
			}
			ws.getRange3(0, 0, rowCount - 1, 0).setWrap(true);
			for (let name in stubs) {
				wsView[name] = stubs[name];
			}

			let arrPages = [];
			wsView.calcPagesPrint(ws.PagePrintOptions, false, 0, arrPages);

			assert.strictEqual(readBeforeMeasured, 0, "no row height is read before the row is measured");
			assert.ok(arrPages.length > 1, "the rows need several pages");
			assert.strictEqual(arrPages.length && arrPages[0].pageRange.r1, 0, "the first page starts with the first row");
			assert.strictEqual(arrPages.length && arrPages[arrPages.length - 1].pageRange.r2, rowCount - 1,
				"the last page ends with the last row");
			// Drawing the pages measures every row, so each page must have room for the measured heights.
			let overfull = [];
			arrPages.forEach(function (page, i) {
				let height = 0;
				for (let r = page.pageRange.r1; r <= page.pageRange.r2; ++r) {
					height += (r < rowCount ? measuredHeight : unmeasuredHeight) * page.scale;
				}
				if (height > page.pageClipRectHeight) {
					overfull.push(i);
				}
			});
			assert.deepEqual(overfull, [], "the measured rows of every page fit on the page");
		} finally {
			for (let name in stubs) {
				delete wsView[name];
			}
			ws.getRange3(0, 0, rowCount - 1, 0).cleanAll();
			ws.setFitToPage(oldFitToPage);
			pageSetup.scale = oldScale;
		}
	});

	QUnit.module("Print page order");

	// Lays out the pages of the first sheet through calcPagesPrint, with every column 64 px and every row 20 px
	// wide; values in cells, given as [row, col], set the printed range. Returns the pages as "c1:r1".
	function printPageStarts(cells, pageOptions, adjustPrint, skipEmptyPages) {
		let ws = api.wbModel.getWorksheet(0);
		let wsView = api.wb.getWorksheet(0);
		let stubs = {
			_getRowHeight: function () {
				return 20;
			},
			_getHeightForPrint: function () {
				return 20;
			},
			_getColumnWidth: function () {
				return 64;
			},
			_getWidthForPrint: function () {
				return 64;
			},
			// this view cannot measure text: the values are short
			_prepareCellTextMetricsCache: function () {
			},
			_addCellTextToCache: function () {
				return null;
			},
			getZoom: function () {
				return 1;
			}
		};
		try {
			for (let name in stubs) {
				wsView[name] = stubs[name];
			}
			cells.forEach(function (cell) {
				ws.getRange3(cell[0], cell[1], cell[0], cell[1]).setValue("x");
			});
			let arrPages = [];
			wsView.calcPagesPrint(pageOptions, false, 0, arrPages, null, adjustPrint, null, skipEmptyPages);
			return arrPages.map(function (page) {
				return page.pageRange.c1 + ":" + page.pageRange.r1;
			});
		} finally {
			for (let name in stubs) {
				delete wsView[name];
			}
			cells.forEach(function (cell) {
				ws.getRange3(cell[0], cell[1], cell[0], cell[1]).cleanAll();
			});
		}
	}

	// New page options as the print dialog can send them: no fit to page, scale 100, the default page order
	function newPageOptions() {
		let pageOptions = new Asc.asc_CPageOptions();
		pageOptions.asc_getPageSetup().asc_setFitToWidth(0);
		pageOptions.asc_getPageSetup().asc_setFitToHeight(0);
		pageOptions.asc_getPageSetup().asc_setScale(100);
		return pageOptions;
	}

	QUnit.test("Pages print down, then across unless the sheet asks for across, then down", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let pageSetup = ws.PagePrintOptions.pageSetup;
		let oldPageOrder = pageSetup.pageOrder;
		let oldFitToPage = !!(ws.sheetPr && ws.sheetPr.FitToPage), oldScale = pageSetup.scale;
		// A1:AN200: 40 columns and 200 rows, several pages across and several down
		let cells = [[0, 0], [199, 39]];
		// The pages in one order, all pages of the first columns first (down) or of the first rows (across).
		// The page size of new page options differs from the sheet's, so the starts come from the pages.
		let ordered = function (pages, down) {
			let starts = function (part) {
				return pages.map(function (page) {
					return Number(page.split(":")[part]);
				}).filter(function (value, index, all) {
					return all.indexOf(value) === index;
				}).sort(function (x, y) {
					return x - y;
				});
			};
			let cols = starts(0), rows = starts(1), result = [];
			if (cols.length < 2 || rows.length < 2 || cols.length * rows.length !== pages.length) {
				return ["not a grid of pages: " + pages.join(" ")];
			}
			(down ? cols : rows).forEach(function (outer) {
				(down ? rows : cols).forEach(function (inner) {
					result.push(down ? outer + ":" + inner : inner + ":" + outer);
				});
			});
			return result;
		};
		let check = function (pages, down, message) {
			assert.deepEqual(pages, ordered(pages, down), message);
		};
		try {
			ws.setFitToPage(false);
			pageSetup.scale = 100;

			pageSetup.pageOrder = AscCommonExcel.ST_PageOrder.downThenOver;
			check(printPageStarts(cells, newPageOptions()), true,
				"down, then over (Excel's default): all pages of the first columns first");
			check(printPageStarts(cells, ws.PagePrintOptions), true, "the same with the sheet's page options");

			// The print dialog can pass new page options with the default order: the sheet's own order counts
			pageSetup.pageOrder = AscCommonExcel.ST_PageOrder.overThenDown;
			check(printPageStarts(cells, newPageOptions()), false,
				"over, then down set on the sheet, new page options: all pages of the first rows first");
			check(printPageStarts(cells, ws.PagePrintOptions), false, "the same with the sheet's page options");
		} finally {
			pageSetup.pageOrder = oldPageOrder;
			ws.setFitToPage(oldFitToPage);
			pageSetup.scale = oldScale;
		}
	});

	QUnit.test("Only the first page with empty pages left out is the first page of the print", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let pageSetup = ws.PagePrintOptions.pageSetup;
		let oldPageOrder = pageSetup.pageOrder;
		let oldFitToPage = !!(ws.sheetPr && ws.sheetPr.FitToPage), oldScale = pageSetup.scale;
		// Values in Z1 (third page across, first down) and A151 (first page across, fourth down) only
		let cells = [[0, 25], [150, 0]];
		let skipEmptyPages = function () {
			return {firstEmptyPage: null, skippedCount: 0, limitReached: false};
		};
		let firstPageOnly = function () {
			let adjustPrint = new Asc.asc_CAdjustPrint();
			adjustPrint.isOnlyFirstPage = true;
			return adjustPrint;
		};
		try {
			ws.setFitToPage(false);
			pageSetup.scale = 100;
			pageSetup.pageOrder = AscCommonExcel.ST_PageOrder.downThenOver;
			let all = printPageStarts(cells, ws.PagePrintOptions, new Asc.asc_CAdjustPrint(), skipEmptyPages());
			assert.deepEqual(all, ["0:144", "20:0"], "down, then over: the pages with values");
			assert.deepEqual(printPageStarts(cells, ws.PagePrintOptions, firstPageOnly(), skipEmptyPages()), [all[0]],
				"only the first page: the first of them");

			pageSetup.pageOrder = AscCommonExcel.ST_PageOrder.overThenDown;
			assert.deepEqual(printPageStarts(cells, ws.PagePrintOptions, firstPageOnly(), skipEmptyPages()), ["20:0"],
				"over, then down: the first page across");
		} finally {
			pageSetup.pageOrder = oldPageOrder;
			ws.setFitToPage(oldFitToPage);
			pageSetup.scale = oldScale;
		}
	});

	QUnit.test("Only the first page of a workbook skips sheets that have no page", function (assert) {
		let first = api.wbModel.getWorksheet(0);
		let second = api.wbModel.createWorksheet(undefined, "Second sheet");
		let views = [api.wb.getWorksheet(0), api.wb.getWorksheet(second.getIndex())];
		// every column 64 px and every row 20 px: this view has no fonts
		let stubs = {
			_getRowHeight: function () {
				return 20;
			},
			_getHeightForPrint: function () {
				return 20;
			},
			_getColumnWidth: function () {
				return 64;
			},
			_getWidthForPrint: function () {
				return 64;
			},
			_prepareCellTextMetricsCache: function () {
			},
			_addCellTextToCache: function () {
				return null;
			},
			getZoom: function () {
				return 1;
			}
		};
		// the sheets the pages of the print come from
		let printedSheets = function (activeSheets) {
			let adjustPrint = new Asc.asc_CAdjustPrint();
			adjustPrint.isOnlyFirstPage = true;
			if (activeSheets) {
				adjustPrint.asc_setActiveSheetsArray(activeSheets);
			} else {
				adjustPrint.asc_setPrintType(Asc.c_oAscPrintType.EntireWorkbook);
			}
			return api.wb.calcPagesPrint(adjustPrint).arrPages.map(function (page) {
				return page.indexWorksheet;
			});
		};
		try {
			// this workbook view has no canvas to zoom: it stays at 100%
			api.wb.getZoom = function () {
				return 1;
			};
			views.forEach(function (wsView) {
				for (let name in stubs) {
					wsView[name] = stubs[name];
				}
			});
			second.getRange3(0, 0, 0, 0).setValue("x");

			assert.deepEqual(printedSheets(), [1], "an empty first sheet: the first page of the second sheet");
			assert.deepEqual(printedSheets([0, 1]), [1], "the same with the sheets to print listed");

			first.getRange3(0, 0, 0, 0).setValue("x");
			assert.deepEqual(printedSheets(), [0], "a first sheet with content: its first page only");
			assert.deepEqual(printedSheets([0, 1]), [0], "the same with the sheets to print listed");

			first.bHidden = true;
			assert.deepEqual(printedSheets(), [1], "a hidden first sheet: the first page of the second sheet");
			assert.deepEqual(printedSheets([0, 1]), [1], "the same with the sheets to print listed");
		} finally {
			delete api.wb.getZoom;
			first.bHidden = false;
			first.getRange3(0, 0, 0, 0).cleanAll();
			views.forEach(function (wsView) {
				for (let name in stubs) {
					delete wsView[name];
				}
			});
			api.wbModel.removeWorksheet(second.getIndex());
			api.wb.wsViews.splice(1, 1);
		}
	});

	QUnit.module("Print pages of a workbook from an ODS file");

	QUnit.test("Empty pages are left out only for a workbook from an ODS file", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let wsView = api.wb.getWorksheet(0);
		let oldSourceFileType = api.wbModel.sourceFileType;
		// Five pages of 50 rows in columns 50-55, away from what the other tests use
		let c1 = 50, c2 = 55, r1 = 1000, rows = 50, count = 5;
		let firstRow = function (index) {
			return r1 + index * rows;
		};
		let pages = function () {
			let arrPages = [];
			for (let i = 0; i < count; ++i) {
				let page = new AscCommonExcel.CPagePrint();
				page.pageRange = new Asc.Range(c1, firstRow(i), c2, firstRow(i) + rows - 1);
				arrPages.push(page);
			}
			return arrPages;
		};
		let index = function (page) {
			return (page.pageRange.r1 - r1) / rows;
		};
		let lastState = null;
		// The pages the print path keeps, the way _calcPagesPrint adds them one by one
		let printedPages = function () {
			let arrPages = [];
			lastState = api.wb.getSkipEmptyPrintPages();
			pages().forEach(function (page) {
				wsView._addPrintPage(arrPages, page, lastState);
			});
			return arrPages.map(index);
		};
		let cell = function (row, col) {
			return ws.getRange3(row, col, row, col);
		};
		let comment = null, sparklineGroup = null;
		try {
			cell(firstRow(4) + 49, c2).setFillColor(new AscCommonExcel.RgbColor(0xFF0000));
			api.wbModel.sourceFileType = Asc.c_oAscFileType.ODS;
			assert.deepEqual(printedPages(), [], "ODS, no content at all: no page is added");
			assert.strictEqual(index(lastState.firstEmptyPage), 0, "ODS, no content at all: the first page is kept for a job without pages");
			assert.strictEqual(lastState.skippedCount, 5, "ODS, no content at all: five pages left out");
			assert.strictEqual(lastState.limitReached, false, "ODS, no content at all: below the page limit");

			let maxPrintPages = AscCommonExcel.c_kMaxPrintPages;
			try {
				AscCommonExcel.c_kMaxPrintPages = 3;
				printedPages();
				assert.strictEqual(lastState.limitReached, true, "ODS: left out pages stop at the page limit");
			} finally {
				AscCommonExcel.c_kMaxPrintPages = maxPrintPages;
			}

			cell(firstRow(0), c1).setValue("first");
			cell(firstRow(4) + 49, c2).setValue("last");

			api.wbModel.sourceFileType = null;
			assert.deepEqual(printedPages(), [0, 1, 2, 3, 4], "unknown source: every page is printed");
			assert.strictEqual(lastState, null, "unknown source: the print path does not leave out pages");
			api.wbModel.sourceFileType = Asc.c_oAscFileType.XLSX;
			assert.deepEqual(printedPages(), [0, 1, 2, 3, 4], "XLSX: every page is printed");

			api.wbModel.sourceFileType = Asc.c_oAscFileType.ODS;
			assert.deepEqual(printedPages(), [0, 4], "ODS: only the pages with values");
			api.wbModel.sourceFileType = Asc.c_oAscFileType.FODS;
			assert.deepEqual(printedPages(), [0, 4], "flat ODS: only the pages with values");
			api.wbModel.sourceFileType = Asc.c_oAscFileType.OTS;
			assert.deepEqual(printedPages(), [0, 4], "ODS template: only the pages with values");
			api.wbModel.sourceFileType = Asc.c_oAscFileType.ODS;

			let diagonal = new AscCommonExcel.Border();
			diagonal.initDefault();
			diagonal.d.setStyle(Asc.c_oAscBorderStyles.Thin);
			diagonal.dd = true;
			cell(firstRow(1) + 5, c1 + 1).setBorderSrc(diagonal);
			assert.deepEqual(printedPages(), [0, 4], "ODS: a diagonal line alone does not count, as in LibreOffice");

			let border = new AscCommonExcel.Border();
			border.initDefault();
			border.b.setStyle(Asc.c_oAscBorderStyles.Thin);
			cell(firstRow(1) + 10, c1 + 2).setBorderSrc(border);
			assert.deepEqual(printedPages(), [0, 1, 4], "ODS: a page with a border is printed");

			cell(firstRow(2) + 20, c1 + 3).setValue("=\"\"");
			assert.deepEqual(printedPages(), [0, 1, 2, 4], "ODS: a page with a formula is printed, also with an empty result");

			cell(firstRow(3) + 30, c1 + 4).setFillColor(new AscCommonExcel.RgbColor(0x00FF00));
			assert.deepEqual(printedPages(), [0, 1, 2, 4], "ODS: a page with a fill only is not printed");

			sparklineGroup = {arrSparklines: [{sqRef: new Asc.Range(c2, firstRow(3) + 40, c2, firstRow(3) + 40)}]};
			ws.aSparklineGroups.push(sparklineGroup);
			assert.deepEqual(printedPages(), [0, 1, 2, 3, 4], "ODS: a page with a sparkline is printed");
			ws.aSparklineGroups.splice(ws.aSparklineGroups.indexOf(sparklineGroup), 1);
			sparklineGroup = null;
			assert.deepEqual(printedPages(), [0, 1, 2, 4], "ODS: without the sparkline the page is left out again");

			comment = new Asc.asc_CCommentData();
			comment.nRow = firstRow(3) + 5;
			comment.nCol = c1;
			ws.aComments.push(comment);
			assert.deepEqual(printedPages(), [0, 1, 2, 3, 4], "ODS: a page with a comment is printed");
		} finally {
			if (sparklineGroup) {
				ws.aSparklineGroups.splice(ws.aSparklineGroups.indexOf(sparklineGroup), 1);
			}
			if (comment) {
				ws.aComments.splice(ws.aComments.indexOf(comment), 1);
			}
			api.wbModel.sourceFileType = oldSourceFileType;
			ws.getRange3(r1, c1, firstRow(count) - 1, c2).cleanAll();
		}
	});

	QUnit.test("Text running in from the left keeps a page and is measured once per layout pass", function (assert) {
		let ws = api.wbModel.getWorksheet(0);
		let wsView = api.wb.getWorksheet(0);
		let oldSourceFileType = api.wbModel.sourceFileType;
		let addCellTextToCache = wsView._addCellTextToCache;
		let getRowHeight = wsView._getRowHeight;
		// One band of 50 rows, the text cell in column 70, pages to its right. The test view cannot measure
		// text (no drawing context), so the measurement is replaced: the text runs 10 columns to the right.
		let col = 70, r1 = 2000, r2 = 2049, row = 2010;
		let page = function (c1, c2) {
			let printPage = new AscCommonExcel.CPagePrint();
			printPage.pageRange = new Asc.Range(c1, r1, c2, r2);
			return printPage;
		};
		let measured = 0;
		try {
			api.wbModel.sourceFileType = Asc.c_oAscFileType.ODS;
			ws.getRange3(row, col, row, col).setValue("text that runs to the right");
			wsView._getRowHeight = function () {
				return 15;
			};
			wsView._addCellTextToCache = function (c, r) {
				if (c === col && r === row) {
					++measured;
				}
				return {flags: {isMerged: function () {
					return false;
				}, wrapText: false}, sideR: 10};
			};
			let arrPages = [];
			let state = api.wb.getSkipEmptyPrintPages();
			[page(71, 73), page(74, 76), page(81, 83), page(1000, 1002)].forEach(function (printPage) {
				wsView._addPrintPage(arrPages, printPage, state);
			});
			assert.deepEqual(arrPages.map(function (printPage) {
				return printPage.pageRange.c1;
			}), [71, 74], "ODS: the pages the text runs into are printed, the pages after its end are not");
			assert.strictEqual(measured, 1, "the text is measured once for all pages to its right");
			assert.strictEqual(wsView._isPrintPageEmpty(new Asc.Range(74, r1, 76, r2)), false, "without a print state the check still works");
		} finally {
			wsView._addCellTextToCache = addCellTextToCache;
			wsView._getRowHeight = getRowHeight;
			api.wbModel.sourceFileType = oldSourceFileType;
			ws.getRange3(r1, col, r2, col).cleanAll();
		}
	});

	QUnit.module("Print a chart sheet");

	// A chart sheet as x2t opens it: no cells, one chart in an absolute anchor. Runs test(ws, wsView, drawing)
	// on it and removes it after.
	function withChartSheet(test) {
		let ws = api.wbModel.createWorksheet(undefined, "Chart sheet");
		let index = ws.getIndex();
		let wsView = api.wb.getWorksheet(index);
		let drawing = new AscFormat.DrawingObjects().createDrawingObject(AscCommon.c_oAscCellAnchorType.cellanchorAbsolute);
		drawing.graphicObject = new AscFormat.CChartSpace();
		ws.Drawings.push(drawing);
		// Setting the sheet's own print scale needs an editor view, which this page has not.
		wsView.recalcPrintScale = function () {
		};
		ws.setFitToPage(false);
		try {
			test(ws, wsView, drawing);
		} finally {
			api.wbModel.removeWorksheet(index);
			api.wb.wsViews.splice(index, 1);
		}
	}

	QUnit.test("A chart sheet is recognised", function (assert) {
		withChartSheet(function (ws, wsView, drawing) {
			let oldSourceFileType = api.wbModel.sourceFileType;
			try {
				assert.ok(ws.isChartSheet(), "a sheet with just a chart in an absolute anchor is a chart sheet");

				ws.getRange3(0, 0, 0, 0).setValue("1");
				assert.notOk(ws.isChartSheet(), "a sheet with a cell and a chart: a worksheet");
				ws.getRange3(0, 0, 0, 0).setValue("");
				assert.ok(ws.getColDataLength() > 0, "the cleared cell is still stored");
				assert.ok(ws.isChartSheet(), "the cell cleared again: a chart sheet");

				drawing.Type = AscCommon.c_oAscCellAnchorType.cellanchorTwoCell;
				assert.notOk(ws.isChartSheet(), "a chart anchored to cells: a worksheet");
				drawing.Type = AscCommon.c_oAscCellAnchorType.cellanchorAbsolute;

				api.wbModel.sourceFileType = Asc.c_oAscFileType.ODS;
				assert.notOk(ws.isChartSheet(), "from ODS, a chart anchored to the page: a worksheet");
			} finally {
				api.wbModel.sourceFileType = oldSourceFileType;
			}
		});
	});

	QUnit.test("A chart sheet is fitted to one page unless it has a fit or scale", function (assert) {
		withChartSheet(function (ws, wsView) {
			let pageSetup = ws.PagePrintOptions.pageSetup;
			// The pages each fit asks for, in place of measuring the chart
			let fits = [];
			wsView.calcPrintScale = function (width, height) {
				fits.push([width, height]);
				return 50;
			};
			let print = function () {
				fits = [];
				wsView.calcPagesPrint(ws.PagePrintOptions, false, ws.getIndex(), []);
				return fits;
			};
			assert.deepEqual(print(), [[1, 1]], "no fit or scale: fitted to one page wide and one page high");

			pageSetup.scale = 50;
			assert.deepEqual(print(), [], "its own scale is kept");
			pageSetup.scale = 100;

			ws.setFitToPage(true);
			pageSetup.fitToWidth = 2;
			pageSetup.fitToHeight = 0;
			assert.deepEqual(print(), [[2, 0]], "its own fit is kept");
		});
	});

	QUnit.test("A chart wider and higher than the page is laid out on one page", function (assert) {
		withChartSheet(function (ws, wsView) {
			// The chart covers 30 columns of 64 px and 60 rows of 20 px, about two pages wide and high at 100%.
			// Cells are not measured: this view has no fonts.
			let stubs = {
				_getColumnWidth: function () {
					return 64;
				},
				_getWidthForPrint: function () {
					return 64;
				},
				_getRowHeight: function () {
					return 20;
				},
				_getHeightForPrint: function () {
					return 20;
				},
				_prepareCellTextMetricsCache: function () {
				},
				getZoom: function () {
					return 1;
				}
			};
			for (let name in stubs) {
				wsView[name] = stubs[name];
			}
			wsView.objectRender = {
				getMaxColRow: function () {
					return {col: 29, row: 59};
				}
			};
			let pages = function () {
				let arrPages = [];
				wsView.calcPagesPrint(ws.PagePrintOptions, false, ws.getIndex(), arrPages);
				return arrPages;
			};

			let arrPages = pages();
			assert.strictEqual(arrPages.length, 1, "one page");
			assert.ok(arrPages[0].scale < 1, "the chart is scaled down to the page");
			assert.ok(arrPages[0].fitChartSheet, "the page is marked as a fitted chart sheet");
			assert.strictEqual(arrPages[0].clone().fitChartSheet, true, "a copy of the page keeps the mark");

			ws.changeRowColBreaks(null, 30, null, false, false);
			ws.changeRowColBreaks(null, 15, null, true, false);
			assert.strictEqual(pages().length, 1, "page breaks don't split a fitted chart sheet");
			ws.changeRowColBreaks(30, null, null, false, false);
			ws.changeRowColBreaks(15, null, null, true, false);

			ws.PagePrintOptions.pageSetup.scale = 100;
			ws.getRange3(0, 0, 0, 0).setValue("1");
			assert.ok(pages().length > 1, "the same sheet with a cell, a worksheet: several pages at 100%");
		});
	});

	QUnit.test("The header and footer of a fitted chart sheet keep their size", function (assert) {
		withChartSheet(function (ws, wsView) {
			let headerFooter = ws.headerFooter;
			let page = new AscCommonExcel.CPagePrint();
			page.scale = 0.5;
			assert.strictEqual(wsView._getHeaderFooterPrintScale(page, headerFooter), 0.5, "a worksheet page: the page scale");
			page.fitChartSheet = true;
			assert.strictEqual(wsView._getHeaderFooterPrintScale(page, headerFooter), 1, "a fitted chart sheet page: 100%");
		});
	});

	QUnit.module("Print empty sheet");

	// Runs drawFunction(wbView) with a stub pdf printer; returns the header and footer draws.
	// opt_beganPages receives the size of every page the stub printer begins.
	// With opt_renderer the stub printer draws on that document renderer, with the real _drawHeaderFooter.
	function drawnHeaderFooters(drawFunction, opt_beganPages, opt_renderer) {
		let wbView = api.wb;
		let wsView = wbView.getWorksheet(0);
		let saved = {
			CPdfPrinter: AscCommonExcel.CPdfPrinter,
			fmgrGraphics: wbView.fmgrGraphics,
			font: wbView.m_oFont,
			stringRender: wsView.stringRender
		};
		let drawn = [];
		// This harness does not lay out the workbook view: give printSheets and drawForPrint what they read.
		AscCommonExcel.CPdfPrinter = function () {
			this.BeginPage = function (width, height) {
				opt_beganPages && opt_beganPages.push({width: width, height: height});
				// like CPdfPrinter: the renderer starts the page (and gets its transform) here
				opt_renderer && opt_renderer.BeginPage(width, height);
			};
			this.EndPage = function () {
				opt_renderer && opt_renderer.EndPage();
			};
			this.DocumentRenderer = opt_renderer;
		};
		wbView.fmgrGraphics = saved.fmgrGraphics || [];
		wbView.m_oFont = saved.font || {clone: function () {}};
		wbView._executeWithoutZoom = function (runFunction) {
			runFunction();
		};
		// print runs at zoom 1 (_executeWithoutZoom); the view has no drawing context to ask
		wbView.getZoom = function () {
			return 1;
		};
		wsView.stringRender = saved.stringRender || {
			addClipRect: function () {},
			removeClipRect: function () {}
		};
		wsView.getZoom = function () {
			return 1;
		};
		if (!opt_renderer) {
			wsView._drawHeaderFooter = function (drawingCtx, page, headerFooterData, index, count, bFooter) {
				drawn.push({page: page, index: index, count: count, footer: bFooter});
			};
		}
		try {
			drawFunction(wbView);
		} finally {
			AscCommonExcel.CPdfPrinter = saved.CPdfPrinter;
			wbView.fmgrGraphics = saved.fmgrGraphics;
			wbView.m_oFont = saved.font;
			delete wbView._executeWithoutZoom;
			delete wbView.getZoom;
			wsView.stringRender = saved.stringRender;
			delete wsView.getZoom;
			delete wsView._drawHeaderFooter;
		}
		return drawn;
	}

	// Header and footer draws of printSheets.
	function printedHeaderFooters(arrPages, adjustPrint, opt_blankPage, opt_beganPages) {
		return drawnHeaderFooters(function (wbView) {
			wbView.printSheets({arrPages: arrPages, blankPage: opt_blankPage || null}, null, adjustPrint);
		}, opt_beganPages);
	}

	// Draws page index of the print preview of printPagesData on a stub preview canvas.
	function drawPrintPreview(wbView, printPagesData, index) {
		let previewState = wbView.printPreviewState;
		let saved = {ctx: previewState.getCtx(), pages: previewState.getPages()};
		let fillCtx = {
			fillRect: function () {}
		};
		previewState.setCtx({
			clear: function () {},
			setFillStyle: function () {
				return fillCtx;
			},
			getWidth: function () {
				return 0;
			},
			getHeight: function () {
				return 0;
			}
		});
		previewState.setPages(printPagesData);
		try {
			wbView.printSheetPrintPreview(index);
		} finally {
			previewState.setCtx(saved.ctx);
			previewState.setPages(saved.pages);
		}
	}
	// Header and footer draws of the print preview of page index.
	function previewHeaderFooters(arrPages, index, opt_blankPage) {
		return drawnHeaderFooters(function (wbView) {
			drawPrintPreview(wbView, {arrPages: arrPages, blankPage: opt_blankPage || null}, index);
		});
	}

	function withHeaderFooter(runFunction) {
		let ws = api.wbModel.getWorksheet(0);
		let headerFooter = ws.headerFooter;
		let pageSetup = ws.PagePrintOptions.pageSetup;
		let saved = {
			oddHeader: headerFooter.oddHeader, oddFooter: headerFooter.oddFooter, scale: pageSetup.scale,
			orientation: pageSetup.orientation, width: pageSetup.width, height: pageSetup.height
		};
		try {
			headerFooter.oddHeader = new Asc.CHeaderFooterData();
			headerFooter.oddHeader.setStr("&CHeader");
			headerFooter.oddFooter = new Asc.CHeaderFooterData();
			headerFooter.oddFooter.setStr("&CPage &P");
			pageSetup.scale = 70;
			// a landscape US Letter page (mm)
			pageSetup.orientation = Asc.c_oAscPageOrientation.PageLandscape;
			pageSetup.width = 215.9;
			pageSetup.height = 279.4;
			runFunction();
		} finally {
			headerFooter.oddHeader = saved.oddHeader;
			headerFooter.oddFooter = saved.oddFooter;
			pageSetup.scale = saved.scale;
			pageSetup.orientation = saved.orientation;
			pageSetup.width = saved.width;
			pageSetup.height = saved.height;
		}
	}

	// The blank page _calcPagesPrintSheet records for sheet 0 when the sheet adds no page.
	function recordedBlankPage(opt_hidden) {
		let wbView = api.wb;
		let ws = api.wbModel.getWorksheet(0);
		let wsView = wbView.getWorksheet(0);
		let printPagesData = new AscCommonExcel.CPrintPagesData();
		// an empty sheet: the layout adds no page
		wsView.calcPagesPrint = function () {};
		if (opt_hidden) {
			ws.getHidden = function () {
				return true;
			};
		}
		try {
			wbView._calcPagesPrintSheet(0, printPagesData, false, new Asc.asc_CAdjustPrint(), null);
		} finally {
			delete wsView.calcPagesPrint;
			delete ws.getHidden;
		}
		return printPagesData.blankPage;
	}

	QUnit.test("A sheet without pages gives the blank page its page size, orientation and scale", function (assert) {
		withHeaderFooter(function () {
			let blankPage = recordedBlankPage();

			assert.ok(blankPage, "the first sheet laid out gives the blank page");
			assert.strictEqual(blankPage && blankPage.indexWorksheet, 0, "of sheet 0");
			assert.strictEqual(blankPage && blankPage.pageWidth, 279.4, "landscape: width of the page is the letter height");
			assert.strictEqual(blankPage && blankPage.pageHeight, 215.9, "landscape: height of the page is the letter width");
			assert.strictEqual(blankPage && blankPage.scale, 0.7, "scale of the page options");
		});
	});

	QUnit.test("A hidden sheet gives no blank page", function (assert) {
		withHeaderFooter(function () {
			assert.strictEqual(recordedBlankPage(true), null, "no sheet laid out: the blank page stays plain");
		});
	});

	QUnit.test("A sheet fitted to pages gives the blank page the fitted scale, not the saved one", function (assert) {
		withHeaderFooter(function () {
			let wbView = api.wb;
			let ws = api.wbModel.getWorksheet(0);
			let wsView = wbView.getWorksheet(0);
			let pageSetup = ws.PagePrintOptions.pageSetup;
			let saved = {
				fitToPage: !!(ws.sheetPr && ws.sheetPr.FitToPage), fitToWidth: pageSetup.fitToWidth, fitToHeight: pageSetup.fitToHeight
			};
			// print runs at zoom 1 (_executeWithoutZoom); the view of this harness has no drawing context to ask
			wsView.getZoom = function () {
				return 1;
			};
			// recalcPrintScale asks the view handlers for the view mode; this harness's view has none
			let handlers = wsView.handlers;
			wsView.handlers = handlers || {trigger: function () {}};
			try {
				// saved with fit to 2 pages wide by 3 tall and a scale of 70 (withHeaderFooter)
				ws.setFitToPage(true);
				pageSetup.fitToWidth = 2;
				pageSetup.fitToHeight = 3;
				let fittedScale = wsView.calcPrintScale(2, 3);
				assert.notStrictEqual(fittedScale, 70, "the fit gives another scale than the saved one");
				// The print panel's entry for the sheet, as asc_getPageOptions(sheet, true) loads it: the saved scale.
				// Laying out the pages updates the sheet's own scale to the fitted one, not this entry.
				let adjustPrint = new Asc.asc_CAdjustPrint();
				adjustPrint.asc_setPageOptionsMap({0: ws.PagePrintOptions.clone(ws)});
				let printPagesData = new AscCommonExcel.CPrintPagesData();

				wbView._calcPagesPrintSheet(0, printPagesData, false, adjustPrint, null);

				let blankPage = printPagesData.blankPage;
				assert.strictEqual(printPagesData.arrPages.length, 0, "the empty sheet adds no page");
				assert.strictEqual(pageSetup.asc_getScale(), fittedScale, "the sheet's own page setup gets the fitted scale");
				assert.strictEqual(adjustPrint.asc_getPageOptionsMap()[0].pageSetup.asc_getScale(), 70, "the entry keeps the saved scale");
				assert.strictEqual(blankPage && blankPage.scale, fittedScale / 100, "the blank page has the fitted scale, like the pages");
			} finally {
				delete wsView.getZoom;
				wsView.handlers = handlers;
				ws.setFitToPage(saved.fitToPage);
				pageSetup.fitToWidth = saved.fitToWidth;
				pageSetup.fitToHeight = saved.fitToHeight;
			}
		});
	});

	QUnit.test("The blank page of an empty print gets the header and footer", function (assert) {
		withHeaderFooter(function () {
			// No sheet has a print page: printSheets prints one blank page, of the sheet laid out.
			let blankPage = recordedBlankPage();
			let began = [];
			let drawn = printedHeaderFooters([], null, blankPage, began);

			assert.deepEqual(began, [{width: 279.4, height: 215.9}], "one page, of the size of the sheet's page");
			assert.strictEqual(drawn.length, 2, "header and footer are drawn on the blank page");
			for (let i = 0; i < drawn.length; i++) {
				let desc = i === 0 ? "header: " : "footer: ";
				let page = drawn[i].page || {};
				assert.strictEqual(drawn[i].footer, i === 1, desc + "drawn in order");
				assert.strictEqual(page.pageWidth, 279.4, desc + "width of the blank page");
				assert.strictEqual(page.pageHeight, 215.9, desc + "height of the blank page");
				assert.strictEqual(page.scale, 0.7, desc + "scale of the sheet");
				assert.strictEqual(drawn[i].index, 0, desc + "page 1");
				assert.strictEqual(drawn[i].count, 1, desc + "of 1 page");
			}
		});
	});

	QUnit.test("An empty print without a sheet laid out prints a plain blank page", function (assert) {
		withHeaderFooter(function () {
			let began = [];
			let drawn = printedHeaderFooters([], null, null, began);
			let defaults = AscCommon.c_oAscPrintDefaultSettings;

			assert.deepEqual(began, [{width: defaults.PageWidth, height: defaults.PageHeight}], "one default page");
			assert.strictEqual(drawn.length, 0, "no header and footer of another sheet");
		});
	});

	// Adds an empty sheet 1 with its own header and footer and makes it the active sheet, then runs runFunction.
	// Sheet 0 keeps the header and footer of withHeaderFooter.
	function withSecondActiveSheet(runFunction) {
		let wb = api.wbModel;
		let wbView = api.wb;
		let active = wb.getActive();
		let ws = wb.createWorksheet(1, "Second");
		try {
			ws.headerFooter.oddHeader = new Asc.CHeaderFooterData();
			ws.headerFooter.oddHeader.setStr("&CSecond header");
			ws.headerFooter.oddFooter = new Asc.CHeaderFooterData();
			ws.headerFooter.oddFooter.setStr("&CSecond footer");
			wb.setActive(1);
			// This harness does not lay out the view of sheet 1 either.
			let wsView = wbView.getWorksheet(1);
			wsView.stringRender = wsView.stringRender || {
				addClipRect: function () {},
				removeClipRect: function () {}
			};
			wsView.getZoom = function () {
				return 1;
			};
			runFunction();
		} finally {
			wb.setActive(active);
			// the later tests use the one-sheet workbook again
			if (wb.removeWorksheet(1) < 0) {
				throw new Error("sheet 1 was not removed");
			}
			wbView.wsViews.splice(1, 1);
		}
	}

	// Runs calcPagesPrint on empty sheets for the whole workbook, as a thumbnail does when opt_onlyFirstPage
	// (its first page only); returns the print pages data and the indexes of the sheets laid out.
	function workbookPrintPages(opt_onlyFirstPage) {
		let wbView = api.wb;
		let adjustPrint = new Asc.asc_CAdjustPrint();
		adjustPrint.asc_setPrintType(Asc.c_oAscPrintType.EntireWorkbook);
		adjustPrint.isOnlyFirstPage = !!opt_onlyFirstPage;
		let laidOut = [];
		let wsViews = [wbView.getWorksheet(0), wbView.getWorksheet(1)];
		wsViews.forEach(function (wsView, index) {
			// an empty sheet: the layout adds no page
			wsView.calcPagesPrint = function () {
				laidOut.push(index);
			};
		});
		wbView.changeZoom = function () {};
		wbView.getZoom = function () {
			return 1;
		};
		try {
			return {printPagesData: wbView.calcPagesPrint(adjustPrint), laidOut: laidOut};
		} finally {
			wsViews.forEach(function (wsView) {
				delete wsView.calcPagesPrint;
			});
			delete wbView.changeZoom;
			delete wbView.getZoom;
		}
	}

	// Header and footer draws of drawFunction on the views of sheets 0 and 1: the sheet and the text drawn.
	function headerFooterTexts(drawFunction, opt_beganPages) {
		let drawn = [];
		drawnHeaderFooters(function (wbView) {
			[0, 1].forEach(function (index) {
				wbView.getWorksheet(index)._drawHeaderFooter = function (drawingCtx, page, headerFooterData, pageIndex, count, bFooter) {
					drawn.push({sheet: index, text: headerFooterData && headerFooterData.str, footer: bFooter});
				};
			});
			try {
				drawFunction(wbView);
			} finally {
				delete wbView.getWorksheet(1)._drawHeaderFooter;
			}
		}, opt_beganPages);
		return drawn;
	}
	// The same for printSheets.
	function printedHeaderFooterTexts(printPagesData, opt_beganPages) {
		return headerFooterTexts(function (wbView) {
			wbView.printSheets(printPagesData, null, null);
		}, opt_beganPages);
	}
	// The same for the first page of the print preview.
	function previewedHeaderFooterTexts(printPagesData) {
		return headerFooterTexts(function (wbView) {
			drawPrintPreview(wbView, printPagesData, 0);
		});
	}

	QUnit.test("The blank page of a thumbnail is the first sheet's, also when another sheet is active", function (assert) {
		withHeaderFooter(function () {
			withSecondActiveSheet(function () {
				let result = workbookPrintPages(true);
				let blankPage = result.printPagesData.blankPage;
				let began = [];
				let drawn = printedHeaderFooterTexts(result.printPagesData, began);

				// sheet 0 gives no page, so the thumbnail goes on to sheet 1, as the whole workbook print does
				assert.deepEqual(result.laidOut, [0, 1], "the thumbnail lays out sheets until one has a page");
				assert.strictEqual(result.printPagesData.arrPages.length, 0, "the empty sheet adds no page");
				assert.strictEqual(blankPage && blankPage.indexWorksheet, 0, "the blank page is sheet 0's, not the active sheet's");
				assert.deepEqual(began, [{width: 279.4, height: 215.9}], "one page, of the size of sheet 0's page");
				assert.deepEqual(drawn, [
					{sheet: 0, text: "&CHeader", footer: false},
					{sheet: 0, text: "&CPage &P", footer: true}
				], "header and footer of sheet 0, not of the active sheet 1");
			});
		});
	});

	QUnit.test("The blank page of an empty workbook is the first sheet's, also when another sheet is active", function (assert) {
		withHeaderFooter(function () {
			withSecondActiveSheet(function () {
				let result = workbookPrintPages();
				let blankPage = result.printPagesData.blankPage;
				let began = [];
				let drawn = printedHeaderFooterTexts(result.printPagesData, began);

				assert.deepEqual(result.laidOut, [0, 1], "both sheets are laid out");
				assert.strictEqual(result.printPagesData.arrPages.length, 0, "the empty sheets add no page");
				assert.strictEqual(blankPage && blankPage.indexWorksheet, 0, "the blank page is the first sheet's, not the last one's");
				assert.deepEqual(began, [{width: 279.4, height: 215.9}], "one page, of the size of sheet 0's page");
				assert.deepEqual(drawn, [
					{sheet: 0, text: "&CHeader", footer: false},
					{sheet: 0, text: "&CPage &P", footer: true}
				], "header and footer of sheet 0, not of the active sheet 1");
			});
		});
	});

	QUnit.test("The print preview of an empty workbook shows the first sheet's header and footer, also when another sheet is active", function (assert) {
		withHeaderFooter(function () {
			withSecondActiveSheet(function () {
				let result = workbookPrintPages();
				let blankPage = result.printPagesData.blankPage;
				let printed = printedHeaderFooterTexts(result.printPagesData);
				let previewed = previewedHeaderFooterTexts(result.printPagesData);

				assert.strictEqual(blankPage && blankPage.indexWorksheet, 0, "the blank page is sheet 0's");
				assert.deepEqual(previewed, [
					{sheet: 0, text: "&CHeader", footer: false},
					{sheet: 0, text: "&CPage &P", footer: true}
				], "the preview draws the header and footer of sheet 0, not of the active sheet 1");
				assert.deepEqual(previewed, printed, "as the printout");
			});
		});
	});

	QUnit.test("The thumbnail of a workbook with a hidden first sheet is the blank page of the first visible sheet", function (assert) {
		withHeaderFooter(function () {
			withSecondActiveSheet(function () {
				let ws = api.wbModel.getWorksheet(0);
				ws.getHidden = function () {
					return true;
				};
				let result;
				try {
					result = workbookPrintPages(true);
				} finally {
					delete ws.getHidden;
				}
				let began = [];
				let drawn = printedHeaderFooterTexts(result.printPagesData, began);
				let defaults = AscCommon.c_oAscPrintDefaultSettings;

				let blankPage = result.printPagesData.blankPage;

				// the hidden sheet 0 gives no page, so the thumbnail goes on to sheet 1, as the whole workbook print does
				assert.deepEqual(result.laidOut, [1], "the first visible sheet is laid out");
				assert.strictEqual(result.printPagesData.arrPages.length, 0, "the empty sheet adds no page");
				assert.strictEqual(blankPage && blankPage.indexWorksheet, 1, "the blank page is sheet 1's");
				assert.deepEqual(began, [{width: defaults.PageWidth, height: defaults.PageHeight}], "one page, of the size of sheet 1's page");
				assert.deepEqual(drawn, [
					{sheet: 1, text: "&CSecond header", footer: false},
					{sheet: 1, text: "&CSecond footer", footer: true}
				], "header and footer of sheet 1, nothing of the hidden sheet 0");
			});
		});
	});

	QUnit.test("A page range past the last page prints a blank page without header and footer", function (assert) {
		withHeaderFooter(function () {
			let drawn = printedHeaderFooters([{indexWorksheet: 0}], {startPageIndex: 5, endPageIndex: 6});
			assert.strictEqual(drawn.length, 0, "nothing of the sheet is drawn on that page");
		});
	});

	QUnit.test("The print preview of an empty print shows the header and footer of the printout", function (assert) {
		withHeaderFooter(function () {
			let blankPage = recordedBlankPage();
			let printed = printedHeaderFooters([], null, blankPage);
			let previewed = previewHeaderFooters([], 0, blankPage);

			assert.strictEqual(previewed.length, 2, "header and footer are drawn in the preview");
			assert.deepEqual(previewed, printed, "same page size, scale and page number as the printout");
		});
	});

	QUnit.test("The print preview of a page past the last page draws no header and footer", function (assert) {
		withHeaderFooter(function () {
			let drawn = previewHeaderFooters([{indexWorksheet: 0}], 5);
			assert.strictEqual(drawn.length, 0, "nothing of the sheet is drawn on that page");
		});
	});

	// Replaces properties of object; returns a function that puts the old ones back.
	function replaceProperties(object, replacements) {
		let restore = [];
		for (let name in replacements) {
			restore.push({name: name, own: Object.prototype.hasOwnProperty.call(object, name), value: object[name]});
			object[name] = replacements[name];
		}
		return function () {
			for (let i = 0; i < restore.length; i++) {
				if (restore[i].own) {
					object[restore[i].name] = restore[i].value;
				} else {
					delete object[restore[i].name];
				}
			}
		};
	}

	// Runs runFunction with text measuring that needs no fonts (as tests/word/common/measurer.js): every
	// character is one glyph whose id is its code point, so a renderer gets the code points of the text.
	function withTextMeasurer(runFunction) {
		const charWidth = 0.5;
		let codePoints = [];
		let restores = [
			replaceProperties(AscFonts, {
				HB_StartString: function () {
					codePoints.length = 0;
				},
				HB_EndString: function () {},
				HB_AppendToString: function (codePoint) {
					codePoints.push(codePoint);
				},
				GetGraphemeWidth: function () {
					return charWidth;
				}
			}),
			replaceProperties(AscFonts.CTextShaper.prototype, {
				FlushWord: function () {
					for (let i = 0; i < codePoints.length; i++) {
						let codePoint = codePoints[i];
						AscFonts.InitGrapheme(0, 0);
						AscFonts.AddGlyphToGrapheme(codePoint, 0, 0, 0, 0);
						let grapheme = AscFonts.GetGrapheme({
							getCount: function () {
								return 1;
							},
							get: function () {
								return codePoint;
							}
						});
						this.FlushGrapheme(grapheme, charWidth, 1, false);
					}
					AscFonts.HB_StartString();
				}
			}),
			replaceProperties(AscCommon.g_oTextMeasurer, {
				SetFontInternal: function () {},
				SetTextPr: function () {},
				SetFontSlot: function () {},
				SetFont: function () {},
				GetHeight: function () {
					return 20;
				},
				GetAscender: function () {
					return 15;
				},
				GetDescender: function () {
					return 5;
				},
				MeasureCode: function () {
					return {Width: charWidth * 10};
				},
				Measure2Code: function () {
					return {Width: charWidth * 10};
				},
				Measure: function () {
					return {Width: charWidth * 10};
				}
			})
		];
		try {
			runFunction();
		} finally {
			for (let i = restores.length - 1; i >= 0; i--) {
				restores[i]();
			}
		}
	}

	// A pdf document renderer that keeps what is drawn on it: the text of every header and footer portion
	// (each sets the print scale as base transform), and where on the page its glyphs go.
	function recordingRenderer() {
		let renderer = new AscCommon.CDocumentRenderer();
		let proto = AscCommon.CDocumentRenderer.prototype;
		let transformY = 0;
		renderer.portions = [];
		renderer.unscaledText = "";
		renderer.SetBaseTransform = function (matrix) {
			proto.SetBaseTransform.call(this, matrix);
			if (matrix) {
				this.portions.push({scale: matrix.sx, text: "", top: null});
			}
		};
		renderer.transform = function (sx, shy, shx, sy, tx, ty) {
			transformY = ty;
			proto.transform.apply(this, arguments);
		};
		// the test loads no fonts: record the glyphs, do not look the font up
		renderer.SetFontInternal = function () {};
		renderer.tg = function (gid, x, y, glyphCodePoints) {
			let text = String.fromCodePoint.apply(String, glyphCodePoints);
			let portion = this.portions[this.portions.length - 1];
			if (!this.m_oBaseTransform || !portion) {
				this.unscaledText += text;
				return;
			}
			portion.text += text;
			if (null === portion.top) {
				portion.top = transformY + y;
			}
		};
		return renderer;
	}

	QUnit.test("The header and footer text of an empty print reaches the pdf renderer, scaled, on the page", function (assert) {
		withHeaderFooter(function () {
			let headerFooter = api.wbModel.getWorksheet(0).headerFooter;
			// no spaces: a space is not drawn as a glyph
			headerFooter.oddFooter = new Asc.CHeaderFooterData();
			headerFooter.oddFooter.setStr("&CPage&P");
			let blankPage = recordedBlankPage();
			let began = [];
			let renderer = recordingRenderer();
			withTextMeasurer(function () {
				drawnHeaderFooters(function (wbView) {
					wbView.printSheets({arrPages: [], blankPage: blankPage}, null, null);
				}, began, renderer);
			});

			assert.deepEqual(began, [{width: 279.4, height: 215.9}], "one page, of the size of the sheet's page");
			assert.deepEqual(renderer.portions.map(function (portion) {
				return portion.text;
			}), ["Header", "Page1"], "the renderer gets the header, then the footer with page number 1");
			assert.strictEqual(renderer.unscaledText, "", "no text is drawn without the print scale");
			for (let i = 0; i < renderer.portions.length; i++) {
				let portion = renderer.portions[i];
				let pageTop = portion.top * portion.scale;
				assert.strictEqual(portion.scale, 0.7, portion.text + ": drawn at the scale of the sheet");
				assert.ok(pageTop > 0 && pageTop < 215.9, portion.text + ": on the page (" + pageTop + " mm from the top)");
			}
			assert.ok(renderer.portions.length === 2 && renderer.portions[0].top < renderer.portions[1].top,
				"the header is above the footer");
		});
	});
});
