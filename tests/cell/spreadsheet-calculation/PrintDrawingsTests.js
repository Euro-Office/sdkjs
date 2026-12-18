/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// Printing a sheet draws each chart, image or shape only on the pages it shows on. Pages are laid out and
// printed through calcPagesPrint and drawForPrint; cells, headers and fonts are stubbed out, and the drawings
// are stand-ins that record the pages they are drawn on.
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

	const colWidth = 64, rowHeight = 20;
	const pxToMm = 25.4 / 96;
	const lastCell = [199, 25];

	function intersects(range, cells) {
		return !!range && range.c1 <= cells[2] && cells[0] <= range.c2 && range.r1 <= cells[3] && cells[1] <= range.r2;
	}

	// Lays out and prints the first sheet, 26 columns and 200 rows of 64 x 20 px cells (several pages across and
	// down), with the stand-in drawings that drawings(pages) returns: {name, cells: [c1, r1, c2, r2], grow, shows}.
	// grow (mm) widens the bounds past the cells, like the corner of a rotated shape or a shadow does; shows are
	// the cells the drawing is seen on. Returns the pages and the drawings each page drew, and the drawings
	// expected on each page.
	function printSheet(drawings, titleRows) {
		let ws = api.wbModel.getWorksheet(0);
		let wsView = api.wb.getWorksheet(0);
		let stubs = {
			_getRowHeight: function () {
				return rowHeight;
			},
			_getHeightForPrint: function () {
				return rowHeight;
			},
			_getColumnWidth: function () {
				return colWidth;
			},
			_getWidthForPrint: function () {
				return colWidth;
			},
			_getColLeft: function (col) {
				return (wsView.cellsLeft || 0) + col * colWidth;
			},
			_getRowTop: function (row) {
				return (wsView.cellsTop || 0) + row * rowHeight;
			},
			getColumnWidth: function (col, units) {
				return colWidth * Asc.getCvtRatio(0, units >= 0 && units <= 3 ? units : 0, 96);
			},
			getRowHeight: function (row, units) {
				return rowHeight * Asc.getCvtRatio(0, units >= 0 && units <= 3 ? units : 0, 96);
			},
			_prepareCellTextMetricsCache: function () {
			},
			_addCellTextToCache: function () {
				return null;
			},
			getZoom: function () {
				return 1;
			},
			drawingCtx: {getPPIX: function () { return 96; }, getPPIY: function () { return 96; }},
			// cells, headers and footers are not drawn
			_setDefaultFont: function () {
			},
			drawHeaderFooter: function () {
			},
			_drawCellsAndBorders: function () {
			},
			_drawGrid: function () {
			},
			stringRender: {addClipRect: function () {}, removeClipRect: function () {}, resetTransform: function () {}}
		};
		let oldObjectRender = wsView.objectRender;
		let oldFitToPage = !!(ws.sheetPr && ws.sheetPr.FitToPage);
		try {
			for (let name in stubs) {
				wsView[name] = stubs[name];
			}
			ws.setFitToPage(false);
			wsView.objectRender = new AscFormat.DrawingObjects();
			if (titleRows) {
				api.asc_changePrintTitles(null, titleRows, 0);
			}
			ws.getRange3(0, 0, 0, 0).setValue("x");
			ws.getRange3(lastCell[0], lastCell[1], lastCell[0], lastCell[1]).setValue("x");
			let pages = [];
			wsView.calcPagesPrint(ws.PagePrintOptions, false, 0, pages);

			let result = {pages: pages, drawn: [], expected: []};
			let page;
			drawings = drawings(pages);
			let objects = wsView.objectRender.getDrawingObjects();
			drawings.forEach(function (item) {
				let c = item.cells, grow = item.grow || 0;
				objects.push({
					boundsFromTo: {from: {col: c[0], row: c[1]}, to: {col: c[2], row: c[3]}},
					graphicObject: {
						bounds: new AscFormat.CGraphicBounds(c[0] * colWidth * pxToMm - grow, c[1] * rowHeight * pxToMm - grow,
							(c[2] + 1) * colWidth * pxToMm + grow, (c[3] + 1) * rowHeight * pxToMm + grow)
					},
					draw: function () {
						page.push(item.name);
					}
				});
			});
			pages.forEach(function (printPage, i) {
				page = [];
				wsView.drawForPrint({DocumentRenderer: {}}, printPage, i, pages);
				result.drawn.push(page);

				// the print titles are drawn first, then the page
				let expected = [];
				[printPage.titleRowRange, printPage.pageRange].forEach(function (range) {
					drawings.forEach(function (item) {
						intersects(range, item.shows || item.cells) && expected.push(item.name);
					});
				});
				result.expected.push(expected);
			});
			return result;
		} finally {
			for (let name in stubs) {
				delete wsView[name];
			}
			wsView.objectRender = oldObjectRender;
			if (titleRows) {
				api.asc_changePrintTitles(null, null, 0);
			}
			ws.getRange3(0, 0, lastCell[0], lastCell[1]).cleanAll();
			ws.setFitToPage(oldFitToPage);
		}
	}

	function pageBelowFirst(pages) {
		return pages.find(function (page) {
			return page.pageRange.c1 === pages[0].pageRange.c1 && page.pageRange.r1 === pages[0].pageRange.r2 + 1;
		});
	}

	QUnit.module("Print drawings");

	QUnit.test("A drawing is printed only on the pages it covers", function (assert) {
		let edge;
		let result = printSheet(function (pages) {
			edge = pages[0].pageRange.r2 + 1;
			return [
				{name: "inside", cells: [1, 2, 3, 10]},
				{name: "across", cells: [1, edge - 3, 3, edge + 3]},
				// ends 8 rows (42 mm) above the next page, its bounds reach 45 mm further
				{name: "grown", cells: [4, edge - 16, 5, edge - 9], grow: 45, shows: [4, edge - 16, 5, edge]},
				{name: "far", cells: [21, 150, 25, 199]}
			];
		});
		let pages = result.pages;
		assert.ok(pages.length >= 6, "the sheet prints on several pages: " + pages.length);
		pages.forEach(function (page, i) {
			assert.deepEqual(result.drawn[i], result.expected[i], "page " + i + " (" + page.pageRange.getName() + ")");
		});
		let below = pageBelowFirst(pages);
		assert.ok(below, "a page below the first one");
		assert.deepEqual(result.drawn[pages.indexOf(below)], ["across", "grown"],
			"the page below draws the drawing across the edge and the one whose bounds reach into it");
	});

	QUnit.test("A drawing in the print titles is printed on every page", function (assert) {
		let result = printSheet(function () {
			return [
				{name: "title", cells: [1, 0, 3, 1]},
				{name: "body", cells: [1, 4, 3, 10]}
			];
		}, "$1:$2");
		let pages = result.pages;
		let below = pageBelowFirst(pages);
		assert.ok(below && below.titleRowRange, "the page below the first one repeats the title rows");
		pages.forEach(function (page, i) {
			assert.deepEqual(result.drawn[i], result.expected[i], "page " + i + " (" + page.pageRange.getName() + ")");
		});
		assert.deepEqual(result.drawn[pages.indexOf(below)], ["title"], "the page below draws the title drawing only");
	});
});
