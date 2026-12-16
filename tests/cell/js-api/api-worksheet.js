/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

(function (window)
{
	QUnit.module("ApiWorksheet");
	QUnit.test("GetSelectedShapes", function (assert) {
		let worksheet = AscTest.JsApi.GetActiveSheet();
		const fill = AscTest.JsApi.CreateSolidFill(AscTest.JsApi.CreateRGBColor(51, 51, 51));
		const stroke = AscTest.JsApi.CreateStroke(0, AscTest.JsApi.CreateNoFill());

		let shapes = [];
		// Create 3 shapes, but select only 2 of them (skip the middle one)
		for(let nShape = 0; nShape < 3; nShape++)
		{
			let shape = worksheet.AddShape("ellipse", 50 * 36000, 50 * 36000, fill, stroke, 0, 0, 0, 0);
			assert.ok(shape, 'Ellipse shape created');
			shapes.push(shape);
			if (nShape !== 1) {
				shape.Select();
			}
		}

		let selectedShapes = worksheet.GetSelectedShapes();
		assert.strictEqual(
			selectedShapes.length,
			2,
			"Count of selected shapes is 2 (first and third)"
		);

		// Verify that selected shapes are the ones we actually selected
		let selectedDrawings = selectedShapes.map(s => s.Drawing);
		assert.ok(
			selectedDrawings.includes(shapes[0].Drawing),
			"First shape is selected"
		);
		assert.ok(
			selectedDrawings.includes(shapes[2].Drawing),
			"Third shape is selected"
		);
		assert.ok(
			!selectedDrawings.includes(shapes[1].Drawing),
			"Second shape is not selected"
		);
	});
	
	QUnit.test("GetSelectedDrawings", function (assert) {
		let worksheet = AscTest.JsApi.GetActiveSheet();

		const fill = AscTest.JsApi.CreateSolidFill(AscTest.JsApi.CreateRGBColor(51, 51, 51));
		const stroke = AscTest.JsApi.CreateStroke(0, AscTest.JsApi.CreateNoFill());

		let shapes = [];
		// Create 3 shapes, but select only 2 of them (skip the middle one)
		for(let nShape = 0; nShape < 3; nShape++)
		{
			let shape = worksheet.AddShape("ellipse", 50 * 36000, 50 * 36000, fill, stroke, 0, 0, 0, 0);
			assert.ok(shape, 'Ellipse shape created');
			shapes.push(shape);
			if (nShape !== 1) {
				shape.Select();
			}
		}

		// Add first image and select it
		let image1 = worksheet.AddImage("https://static.onlyoffice.com/assets/docs/samples/img/presentation_sky.png", 60 * 36000, 35 * 36000, 0, 2 * 36000, 0, 3 * 36000);
		assert.ok(image1, 'First image created');
		image1.Select();

		// Add second image but don't select it
		let image2 = worksheet.AddImage("https://static.onlyoffice.com/assets/docs/samples/img/presentation_sky.png", 60 * 36000, 35 * 36000, 0, 2 * 36000, 0, 3 * 36000);
		assert.ok(image2, 'Second image created');

		let selectedDrawings = worksheet.GetSelectedDrawings();
		assert.strictEqual(
			selectedDrawings.length,
			3,
			"Count of selected drawings is 3 (2 shapes + 1 image)"
		);

		// Verify that selected drawings are the ones we actually selected
		let selectedDrawingsInner = selectedDrawings.map(d => d.Drawing);
		assert.ok(
			selectedDrawingsInner.includes(shapes[0].Drawing),
			"First shape is selected"
		);
		assert.ok(
			selectedDrawingsInner.includes(shapes[2].Drawing),
			"Third shape is selected"
		);
		assert.ok(
			selectedDrawingsInner.includes(image1.Drawing),
			"First image is selected"
		);
		assert.ok(
			!selectedDrawingsInner.includes(shapes[1].Drawing),
			"Second shape is not selected"
		);
		assert.ok(
			!selectedDrawingsInner.includes(image2.Drawing),
			"Second image is not selected"
		);
	});

	QUnit.test("GetDrawingsByName", function (assert) {
		let worksheet = AscTest.JsApi.GetActiveSheet();
		let workbook = AscTest.JsApi.GetActiveWorkbook();

		const fill = AscTest.JsApi.CreateSolidFill(AscTest.JsApi.CreateRGBColor(255, 111, 61));
		const stroke = AscTest.JsApi.CreateStroke(0, AscTest.JsApi.CreateNoFill());

		let shape1 = worksheet.AddShape("cube", 3212465, 963295, fill, stroke, 0, 0, 0, 0);
		let shape2 = worksheet.AddShape("rect", 3212465, 963295, fill, stroke, 0, 0, 0, 0);

		shape1.SetName("Shape1");
		shape2.SetName("Shape2");

		let drawings = workbook.GetDrawingsByName(["Shape1", "Shape2"]);
		assert.strictEqual(drawings.length, 2, 'Check GetDrawingsByName returns 2 drawings');

		let drawingsFiltered = workbook.GetDrawingsByName(["Shape1"]);
		assert.strictEqual(drawingsFiltered.length, 1, 'Check GetDrawingsByName returns 1 drawing');
		assert.strictEqual(drawingsFiltered[0].GetName(), "Shape1", 'Check filtered drawing has correct name');
	});

	QUnit.test("SetVisible", function (assert) {
		const sheet = AscTest.JsApi.AddSheet("TestSetVisible_" + Date.now());

		assert.strictEqual(sheet.SetVisible(false), true, "SetVisible returns true");
		assert.strictEqual(sheet.GetVisible(), false, "Sheet is hidden after SetVisible(false)");

		assert.strictEqual(sheet.SetVisible(true), true, "SetVisible returns true");
		assert.strictEqual(sheet.GetVisible(), true, "Sheet is visible after SetVisible(true)");

		sheet.Delete();
	});

	QUnit.test("SetActive", function (assert) {
		const newSheet = AscTest.JsApi.AddSheet("TestSetActive_" + Date.now());

		const firstSheet = AscTest.JsApi.GetSheet(0);
		assert.strictEqual(firstSheet.SetActive(), true, "SetActive returns true");
		assert.strictEqual(AscTest.JsApi.GetActiveSheet().GetName(), firstSheet.GetName(), "First sheet is active after SetActive");

		newSheet.Delete();
	});

	QUnit.test("SetRowHeight", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		assert.strictEqual(sheet.SetRowHeight(0, 30), true, "SetRowHeight returns true");
		assert.strictEqual(sheet.GetRange("A1").GetRowHeight(), 30, "GetRowHeight returns the value that was set");
	});

	QUnit.test("SetColumnWidth", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		sheet.worksheet.workbook.maxDigitWidth = 7;

		// Number argument — column index (0-based)
		assert.strictEqual(sheet.SetColumnWidth(0, 10), true, "SetColumnWidth(0, 10) returns true");
		assert.strictEqual(sheet.GetRange("A1").GetColumnWidth(), 10, "Column A has width 10 after SetColumnWidth(0, 10)");

		// Numeric string — same as number
		assert.strictEqual(sheet.SetColumnWidth("1", 12), true, 'SetColumnWidth("1", 12) returns true');
		assert.strictEqual(sheet.GetRange("B1").GetColumnWidth(), 12, 'Column B (index 1) has width 12 after SetColumnWidth("1", 12)');

		// Single column letter
		assert.strictEqual(sheet.SetColumnWidth("C", 15), true, 'SetColumnWidth("C", 15) returns true');
		assert.strictEqual(sheet.GetRange("C1").GetColumnWidth(), 15, 'Column C has width 15 after SetColumnWidth("C", 15)');

		// Single column range "X:X"
		assert.strictEqual(sheet.SetColumnWidth("D:D", 20), true, 'SetColumnWidth("D:D", 20) returns true');
		assert.strictEqual(sheet.GetRange("D1").GetColumnWidth(), 20, 'Column D has width 20 after SetColumnWidth("D:D", 20)');

		// Multi-column range "X:Y"
		assert.strictEqual(sheet.SetColumnWidth("E:G", 25), true, 'SetColumnWidth("E:G", 25) returns true');
		assert.strictEqual(sheet.GetRange("E1").GetColumnWidth(), 25, 'Column E has width 25 after SetColumnWidth("E:G", 25)');
		assert.strictEqual(sheet.GetRange("F1").GetColumnWidth(), 25, 'Column F has width 25 after SetColumnWidth("E:G", 25)');
		assert.strictEqual(sheet.GetRange("G1").GetColumnWidth(), 25, 'Column G has width 25 after SetColumnWidth("E:G", 25)');

		// Untouched column keeps its previous width
		assert.notStrictEqual(sheet.GetRange("H1").GetColumnWidth(), 25, "Column H is not affected by SetColumnWidth(\"E:G\", 25)");

		// Row ranges are not columns
		const widthOfB = sheet.GetRange("B1").GetColumnWidth();
		assert.strictEqual(sheet.SetColumnWidth("1:3", 30), false, 'SetColumnWidth("1:3", 30) returns false');
		assert.strictEqual(sheet.SetColumnWidth("$1:$3", 30), false, 'SetColumnWidth("$1:$3", 30) returns false');
		assert.strictEqual(sheet.GetRange("B1").GetColumnWidth(), widthOfB, "A row range leaves the columns unchanged");

		// Cell range sets the columns it spans
		assert.strictEqual(sheet.SetColumnWidth("I1:J5", 22), true, 'SetColumnWidth("I1:J5", 22) returns true');
		assert.strictEqual(sheet.GetRange("J1").GetColumnWidth(), 22, 'Column J has width 22 after SetColumnWidth("I1:J5", 22)');

		// Multi-letter column reference
		assert.strictEqual(sheet.SetColumnWidth("AA", 18), true, 'SetColumnWidth("AA", 18) returns true');
		assert.strictEqual(sheet.GetRange("AA1").GetColumnWidth(), 18, 'Column AA has width 18 after SetColumnWidth("AA", 18)');

		// Arbitrary invalid string — returns false and does not change any column width
		const widthA = sheet.GetRange("A1").GetColumnWidth();
		const widthC = sheet.GetRange("C1").GetColumnWidth();
		const widthAA = sheet.GetRange("AA1").GetColumnWidth();
		assert.strictEqual(sheet.SetColumnWidth("not_a_range", 99), false, 'SetColumnWidth("not_a_range", 99) returns false');
		assert.strictEqual(sheet.GetRange("A1").GetColumnWidth(), widthA, "Column A width unchanged after invalid range");
		assert.strictEqual(sheet.GetRange("C1").GetColumnWidth(), widthC, "Column C width unchanged after invalid range");
		assert.strictEqual(sheet.GetRange("AA1").GetColumnWidth(), widthAA, "Column AA width unchanged after invalid range");
	});

	QUnit.test("SetDisplayGridlines", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();

		assert.strictEqual(sheet.SetDisplayGridlines(false), true, "SetDisplayGridlines returns true");
		assert.strictEqual(sheet.worksheet.sheetViews[0].showGridLines, false, "Gridlines are hidden after SetDisplayGridlines(false)");

		assert.strictEqual(sheet.SetDisplayGridlines(true), true, "SetDisplayGridlines returns true");
		assert.strictEqual(sheet.worksheet.sheetViews[0].showGridLines, true, "Gridlines are visible after SetDisplayGridlines(true)");
	});

	QUnit.test("SetDisplayHeadings", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();

		assert.strictEqual(sheet.SetDisplayHeadings(false), true, "SetDisplayHeadings returns true");
		assert.strictEqual(sheet.worksheet.sheetViews[0].showRowColHeaders, false, "Headings are hidden after SetDisplayHeadings(false)");

		assert.strictEqual(sheet.SetDisplayHeadings(true), true, "SetDisplayHeadings returns true");
		assert.strictEqual(sheet.worksheet.sheetViews[0].showRowColHeaders, true, "Headings are visible after SetDisplayHeadings(true)");
	});

	QUnit.test("SetLeftMargin", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const nPoints = 72;

		assert.strictEqual(sheet.SetLeftMargin(nPoints), true, "SetLeftMargin returns true");
		assert.strictEqual(sheet.GetLeftMargin(), nPoints, "GetLeftMargin returns the value that was set");
	});

	QUnit.test("SetRightMargin", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const nPoints = 72;

		assert.strictEqual(sheet.SetRightMargin(nPoints), true, "SetRightMargin returns true");
		assert.strictEqual(sheet.GetRightMargin(), nPoints, "GetRightMargin returns the value that was set");
	});

	QUnit.test("SetTopMargin", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const nPoints = 72;

		assert.strictEqual(sheet.SetTopMargin(nPoints), true, "SetTopMargin returns true");
		assert.strictEqual(sheet.GetTopMargin(), nPoints, "GetTopMargin returns the value that was set");
	});

	QUnit.test("SetBottomMargin", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const nPoints = 72;

		assert.strictEqual(sheet.SetBottomMargin(nPoints), true, "SetBottomMargin returns true");
		assert.strictEqual(sheet.GetBottomMargin(), nPoints, "GetBottomMargin returns the value that was set");
	});

	QUnit.test("SetPageOrientation", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();

		assert.strictEqual(sheet.SetPageOrientation("xlLandscape"), true, "SetPageOrientation returns true");
		assert.strictEqual(sheet.GetPageOrientation(), "xlLandscape", "GetPageOrientation returns xlLandscape after setting it");

		assert.strictEqual(sheet.SetPageOrientation("xlPortrait"), true, "SetPageOrientation returns true");
		assert.strictEqual(sheet.GetPageOrientation(), "xlPortrait", "GetPageOrientation returns xlPortrait after setting it");
	});

	QUnit.test("SetPrintHeadings", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();

		assert.strictEqual(sheet.SetPrintHeadings(true), true, "SetPrintHeadings returns true");
		assert.strictEqual(sheet.GetPrintHeadings(), true, "GetPrintHeadings returns true after SetPrintHeadings(true)");

		assert.strictEqual(sheet.SetPrintHeadings(false), true, "SetPrintHeadings returns true");
		assert.strictEqual(sheet.GetPrintHeadings(), false, "GetPrintHeadings returns false after SetPrintHeadings(false)");
	});

	QUnit.test("SetPrintGridlines", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();

		assert.strictEqual(sheet.SetPrintGridlines(true), true, "SetPrintGridlines returns true");
		assert.strictEqual(sheet.GetPrintGridlines(), true, "GetPrintGridlines returns true after SetPrintGridlines(true)");

		assert.strictEqual(sheet.SetPrintGridlines(false), true, "SetPrintGridlines returns true");
		assert.strictEqual(sheet.GetPrintGridlines(), false, "GetPrintGridlines returns false after SetPrintGridlines(false)");
	});

	function recordFreezePane(fn) {
		const proto = AscCommonExcel.WorksheetView.prototype;
		const freezePane = proto.freezePane;
		const calls = [];
		// The test page has no visible sheet view to freeze, so record the call instead
		proto.freezePane = function () { calls.push([this.model.getName()].concat(Array.prototype.slice.call(arguments))); };
		try {
			fn();
		} finally {
			proto.freezePane = freezePane;
		}
		return calls;
	}

	QUnit.test("FreezeActiveRange", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const calls = recordFreezePane(function () {
			sheet.GetRange("C3").Select();
			sheet.FreezeActiveRange();
		});
		sheet.GetRange("A1").Select();
		assert.deepEqual(calls, [[sheet.GetName(), null, 2, 2]], "Freezes panes at the active cell C3");
	});

	QUnit.test("FreezeActiveRange on an inactive sheet freezes that sheet", function (assert) {
		const active = AscTest.JsApi.GetActiveSheet();
		const other = AscTest.JsApi.AddSheet("TestFreeze_" + Date.now());
		active.SetActive();
		other.worksheet.selectionRange.activeCell = new AscCommon.CellBase(4, 3);
		try {
			assert.strictEqual(AscTest.Editor.wb.getWorksheet().model.getName(), active.GetName(), "Precondition: the first sheet is the active view");
			const calls = recordFreezePane(function () { other.FreezeActiveRange(); });
			assert.deepEqual(calls, [[other.GetName(), null, 3, 4]], "Freezes the sheet it is called on at its own active cell D5");
			assert.strictEqual(AscTest.Editor.wb.getWorksheet().model.getName(), active.GetName(), "The active sheet does not change");
		} finally {
			other.Delete();
		}
	});

	QUnit.test("Builder classes are exported", function (assert) {
		["ApiDrawing", "ApiWorksheet", "ApiRange", "ApiName", "ApiAutoFilter", "ApiColor", "ApiWorkbook",
			"ApiPivotTable", "ApiPivotField", "ApiPivotDataField", "ApiPivotItem", "ApiPivotFilters"].forEach(function (name) {
			assert.strictEqual(typeof AscBuilder.Cell[name], "function", "AscBuilder.Cell." + name + " is exported");
		});
		assert.ok(AscTest.JsApi.GetActiveSheet() instanceof AscBuilder.Cell.ApiWorksheet, "Exported ApiWorksheet is the class of the sheet objects");
	});

	QUnit.test("GetComments: comments get the workbook view without an editor this (bug 80503)", function (assert) {
		const comments = AscTest.Editor.wbModel.aComments;
		const data = new Asc.asc_CCommentData();
		data.asc_putText("Comment for bug 80503");
		data.asc_putDocumentFlag(true);
		comments.push(data);
		try {
			const result = AscBuilder.Cell.Api.GetComments.call({});
			const found = result.filter(function (comment) { return comment.GetText() === "Comment for bug 80503"; });
			assert.strictEqual(found.length, 1, "GetComments returns the comment");
			assert.ok(found.length && found[0].WB === AscTest.Editor.wb, "Returned comment holds the workbook view, needed by SetText and Delete");
		} finally {
			comments.splice(comments.indexOf(data), 1);
		}
	});

	QUnit.test("Delete", function (assert) {
		const sheetName = "TestDelete_" + Date.now();
		const sheet = AscTest.JsApi.AddSheet(sheetName);
		const countBefore = AscTest.JsApi.GetSheets().length;

		assert.strictEqual(sheet.Delete(), true, "Delete returns true");
		assert.strictEqual(AscTest.JsApi.GetSheets().length, countBefore - 1, "Sheet count decreased after Delete");
		assert.strictEqual(AscTest.JsApi.GetSheet(sheetName), null, "Deleted sheet is no longer accessible by name");
	});

})(window);

