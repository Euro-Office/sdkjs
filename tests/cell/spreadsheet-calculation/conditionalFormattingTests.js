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

$(function () {

	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype._loadFonts = function (fonts, callback) {
		callback();
	};
	Asc.spreadsheet_api.prototype.onEndLoadFile = function (fonts, callback) {
		// the document is opened below, a second open throws
	};
	AscCommonExcel.WorkbookView.prototype._calcMaxDigitWidth = function () {
	};
	AscCommonExcel.WorkbookView.prototype._init = function () {
	};
	AscCommonExcel.WorkbookView.prototype._isLockedUserProtectedRange = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorkbookView.prototype._onWSSelectionChanged = function () {
	};
	AscCommonExcel.WorkbookView.prototype.showWorksheet = function () {
	};
	AscCommonExcel.WorkbookView.prototype.recalculateDrawingObjects = function () {
	};
	AscCommonExcel.WorkbookView.prototype.restoreFocus = function () {
	};
	AscCommonExcel.WorksheetView.prototype._init = function () {
	};
	AscCommonExcel.WorksheetView.prototype.updateRanges = function () {
	};
	AscCommonExcel.WorksheetView.prototype._autoFitColumnsWidth = function () {
	};
	AscCommonExcel.WorksheetView.prototype.cleanSelection = function () {
	};
	AscCommonExcel.WorksheetView.prototype._drawSelection = function () {
	};
	AscCommonExcel.WorksheetView.prototype._scrollToRange = function () {
	};
	AscCommonExcel.WorksheetView.prototype.draw = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareDrawingObjects = function () {
	};
	AscCommonExcel.WorksheetView.prototype._initCellsArea = function () {
	};
	AscCommonExcel.WorksheetView.prototype.getZoom = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareCellTextMetricsCache = function () {
	};
	AscCommonExcel.WorksheetView.prototype._getCellCache = function (col, row) {
		let _cell = null;
		this.model.getRange3(row, col, row, col)._foreachNoEmpty(function(cell, row, col) {
			if (cell && !cell.isEmptyTextString()) {
				_cell = {cellType: cell.getType()}
			}
		}, null, true);
		return _cell;
	};

	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	AscCommonExcel.WorksheetView.prototype._isLockedCells = function (range, subType, callback) {
		callback(true);
		return true;
	};
	AscCommonExcel.WorksheetView.prototype._isLockedAll = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorksheetView.prototype._isLockedFrozenPane = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorksheetView.prototype._updateVisibleColsCount = function () {
	};
	AscCommonExcel.WorksheetView.prototype._calcActiveCellOffset = function () {
	};

	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	Asc.ReadDefTableStyles = function(){};

	var api = new Asc.spreadsheet_api({
		'id-view': 'editor_sdk'
	});
	api.FontLoader = {
		LoadDocumentFonts: function() {}
	};
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();
	api._onEndLoadSdk();
	api.isOpenOOXInBrowser = false;
	api.OpenDocumentFromBin(null, AscCommon.getEmpty());
	api.initCollaborativeEditing({});
	api.wb = new AscCommonExcel.WorkbookView(api.wbModel, api.controller, api.handlers, api.HtmlElement,
		api.topLineEditorElement, api, api.collaborativeEditing, api.fontRenderingMode);
	var wb = api.wbModel;
	wb.handlers.add("getSelectionState", function () {
		return null;
	});
	wb.handlers.add("getLockDefNameManagerStatus", function () {
		return true;
	});
	wb.handlers.add("asc_onConfirmAction", function (test1, callback) {
		callback(true);
	});
	api.wb.cellCommentator = new AscCommonExcel.CCellCommentator({
		model: api.wbModel.aWorksheets[0],
		collaborativeEditing: null,
		draw: function() {
		},
		handlers: {
			trigger: function() {
				return false;
			}
		}
	});

	AscCommonExcel.CCellCommentator.prototype.isLockedComment = function (oComment, callbackFunc) {
		callbackFunc(true);
	};
	AscCommonExcel.CCellCommentator.prototype.drawCommentCells = function () {
	};
	AscCommonExcel.CCellCommentator.prototype.ascCvtRatio = function () {
	};

	var wsView = api.wb.getWorksheet(0);
	wsView.handlers = api.handlers;
	wsView.objectRender = new AscFormat.DrawingObjects();
	var ws = api.wbModel.aWorksheets[0];

	var getRange = function (c1, r1, c2, r2) {
		return new window["Asc"].Range(c1, r1, c2, r2);
	};
	const clearData = function (c1, r1, c2, r2) {
		ws.autoFilters.deleteAutoFilter(getRange(0,0,0,0));
		ws.removeRows(r1, r2, false);
		ws.removeCols(c1, c2);
	};

	function checkUndoRedo(fBefore, fAfter, desc) {
		fAfter("after_" + desc);
		AscCommon.History.Undo();
		fBefore("undo_" + desc);
		AscCommon.History.Redo();
		fAfter("redo_" + desc);
		AscCommon.History.Undo();
	}

	let getRgbColor = function(clr){
		var color = (typeof(clr) == 'object') ? clr.color : clr;

		color=color.replace(/#/,'');
		if(color.length==3) color=color.replace(/(.)/g,'$1$1');
		color=parseInt(color,16);
		var c = new Asc.asc_CColor();
		c.put_type( (typeof(clr) == 'object' && clr.effectId !== undefined)? Asc.c_oAscColor.COLOR_TYPE_SCHEME : Asc.c_oAscColor.COLOR_TYPE_SRGB);
		c.put_r(color>>16);
		c.put_g((color&0xff00)>>8);
		c.put_b(color&0xff);
		c.put_a(0xff);
		if (clr.effectId !== undefined)
			c.put_value(clr.effectId);
		return c;
	};

	function compareAscColorAndRgbColor (ascColor, rgbColor) {
		if ((ascColor && !rgbColor) || (!ascColor && rgbColor)) {
			return false;
		}
		return ascColor.get_r() === rgbColor.getR() && ascColor.get_g() === rgbColor.getG() && ascColor.get_b() === rgbColor.getB();
	};

	QUnit.test('Conditional formatting: test apply to', function (assert) {

		let tableOptions = new AscCommonExcel.AddFormatTableOptions();
		tableOptions.range = "A1:B3";
		api.asc_addAutoFilter("TableStyleMedium2", tableOptions);

		let cf = new AscCommonExcel.CConditionalFormattingRule();
		cf.asc_setType(Asc.c_oAscCFType.cellIs);
		cf.asc_setLocation("A5");

		api.asc_setCF([cf]);

		wsView.setSelection(new Asc.Range(0, 4, 0, 4));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		let cfLocation;
		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		let ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$5", "compare location conditional formatting in cell");


		cf = new AscCommonExcel.CConditionalFormattingRule();
		cf.asc_setType(Asc.c_oAscCFType.cellIs);
		cf.asc_setLocation("=Table1[Column1]");

		api.asc_setCF([cf]);

		wsView.setSelection(new Asc.Range(0, 1, 0, 1));
		modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);

		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$2:$A$4", "compare location conditional formatting in table");


		clearData(0, 6, 0, 6);
	});


	QUnit.test("Test: \"simple tests\"", function (assert) {
		let testData = [
			["100"]
		];

		let range = ws.getRange4(0, 0);
		range.fillData(testData);


		let newRule = new AscCommonExcel.CConditionalFormattingRule();
		newRule.asc_setType(Asc.c_oAscCFType.cellIs);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("9C0006");
		let fillColor = getRgbColor("FFC7CE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		newRule.asc_setDxf(xfs);
		newRule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		newRule.asc_setValue1("99");
		newRule.asc_setLocation("$A$1");

		api.asc_setCF([newRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, AscCommon.gc_nMaxCol0, AscCommon.gc_nMaxRow0)]));

		wsView.setSelection(new Asc.Range(0, 0, 0, 0));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);

		let cfLocation;
		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		let ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$1", "compare location conditional formatting");


		let compiledStyle = ws.getCompiledStyle(0, 0);
		let rgbColor = compiledStyle.fill.bg();
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor), true, "compare fill color _1");


		//Clearing data of sheet
		clearData(0, 0, 1, 8);
	});

	QUnit.test('Conditional formatting: contains text tests', function (assert) {
		// Preparing test data
		let testData = [
			["This is sample text"],
			["Text with sample word"],
			["No matching here"],
			["SAMPLE in uppercase"]
		];

		let range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Test 1: Check simple text condition
		let textRule = new AscCommonExcel.CConditionalFormattingRule();
		textRule.asc_setType(Asc.c_oAscCFType.containsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("2F75B5");
		let fillColor = getRgbColor("BDD7EE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		textRule.asc_setDxf(xfs);
		textRule.asc_setContainsText("sample");
		textRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([textRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check that the rule was applied
		wsView.setSelection(new Asc.Range(0, 0, 0, 0));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		assert.ok(modelCf && modelCf[0] && modelCf[0][0], "CF rule exists");

		// Check that the style was applied to cells with 'sample'
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1.fill.bg();
		let rgbColor2 = compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 matches 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 matches 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't match 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 matches 'sample' condition (case insensitive)");

		// Test 2: Check cell reference in condition
		clearData(0, 0, 0, 4);

		// New test data
		testData = [
			["apple"], // A1: search word
			["This is an apple text"], // A2: contains the word
			["Orange juice"], // A3: doesn't contain the word
			["Pineapple is good"] // A4: contains the word as part of another word
		];

		range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Create rule with cell reference
		let cellRefRule = new AscCommonExcel.CConditionalFormattingRule();
		cellRefRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("006400");
		fillColor = getRgbColor("C6EFCE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		cellRefRule.asc_setDxf(xfs);
		cellRefRule.asc_setContainsText("=A1"); // Cell reference, not text
		cellRefRule.asc_setLocation("$A$2:$A$4");

		api.asc_setCF([cellRefRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 3)]));

		// Check that the rule was applied
		wsView.setSelection(new Asc.Range(0, 1, 0, 1));
		modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		assert.ok(modelCf && modelCf[0] && modelCf[0][0], "CF rule with cell reference exists");

		// Check that the style was applied to cells with 'apple'
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 matches value from A1");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), true, "Cell A3 doesn't match value from A1");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 matches value from A1 (as part of word)");

		// Test 3: Check begins with / ends with
		clearData(0, 0, 0, 5);

		// New test data for begins/ends with
		testData = [
			["Spreadsheet testing"],
			["Testing Spreadsheet"],
			["Microsoft Spreadsheet"],
			["spreadsheet lowercase"]
		];

		range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Rule "Begins with Spreadsheet"
		let beginsWithRule = new AscCommonExcel.CConditionalFormattingRule();
		beginsWithRule.asc_setType(Asc.c_oAscCFType.beginsWith);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		fillColor = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		beginsWithRule.asc_setDxf(xfs);
		beginsWithRule.asc_setContainsText("Spreadsheet");
		beginsWithRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([beginsWithRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check cell styles
		compiledStyle1 = ws.getCompiledStyle(0, 0);
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 begins with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), false, "Cell A2 doesn't begin with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't begin with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 begins with 'spreadsheet' (case insensitive)");

		// Clean up data after tests
		clearData(0, 0, 0, 5);
	});

	QUnit.test('Conditional formatting: not contains text tests', function (assert) {
		// Preparing test data
		let testData = [
			["Report 2023"],
			["Sales data"],
			["Error in data"],
			["Missing values"]
		];

		let range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Rule "Does not contain Error"
		let notContainsRule = new AscCommonExcel.CConditionalFormattingRule();
		notContainsRule.asc_setType(Asc.c_oAscCFType.notContainsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("3F3F76");
		let fillColor = getRgbColor("B4C6E7");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		notContainsRule.asc_setDxf(xfs);
		notContainsRule.asc_setContainsText("Error");
		notContainsRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([notContainsRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check cell styles
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		let rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 doesn't contain 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 doesn't contain 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 contains 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 doesn't contain 'Error'");

		// Clean up data after tests
		clearData(0, 0, 5, 5);
	});

	QUnit.test('Conditional formatting: rule formula with CELL("prefix"), CELL("format"), CELL("color"), CELL("parentheses")', function (assert) {
		// One column per CELL type. Each rule reads the cell it formats: row 1 matches the rule, row 2 does not.
		ws.getRange4(0, 0).fillData([["a", "1", "1", "1"], ["b", "1", "1", "1"]]);
		ws.getRange2("A1").setAlignHorizontal(AscCommon.align_Center);
		ws.getRange2("B1").setNumFormat("0.00");
		ws.getRange2("C1").setNumFormat("0;[Red]-0");
		ws.getRange2("D1").setNumFormat("(0)");

		let fillColor = getRgbColor("C6EFCE");
		let formulas = ['=CELL("prefix",A1)="^"', '=CELL("format",B1)<>"G"', '=CELL("color",C1)=1', '=CELL("parentheses",D1)=1'];
		let locations = ["$A$1:$A$2", "$B$1:$B$2", "$C$1:$C$2", "$D$1:$D$2"];
		for (let i = 0; i < formulas.length; ++i) {
			let rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.asc_setType(Asc.c_oAscCFType.expression);
			let xfs = new Asc.asc_CellXfs();
			xfs.asc_setFillColor(fillColor);
			rule.asc_setDxf(xfs);
			rule.asc_setValue1(formulas[i]);
			rule.asc_setLocation(locations[i]);
			api.asc_setCF([rule]);
		}
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 3, 1)]));

		["prefix", "format", "color", "parentheses"].forEach(function (type, col) {
			let error = null;
			let compiledStyle1, compiledStyle2;
			try {
				compiledStyle1 = ws.getCompiledStyle(0, col);
				compiledStyle2 = ws.getCompiledStyle(1, col);
			} catch (e) {
				error = e;
			}
			assert.strictEqual(error && error.toString(), null, type + ": compiling the style does not recurse");

			let rgbColor1 = compiledStyle1 && compiledStyle1.fill && compiledStyle1.fill.bg();
			let rgbColor2 = compiledStyle2 && compiledStyle2.fill && compiledStyle2.fill.bg();
			assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, type + ": row 1 is highlighted");
			assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), false, type + ": row 2 is not highlighted");
		});

		// Clean up data after tests
		clearData(0, 0, 3, 1);
	});

	QUnit.test('Conditional formatting: asc_setContainsText with formula and text', function (assert) {
		// Preparing test data
		let testData = [
			["Product"], // A1: header
			["CPU Intel"], // A2
			["Graphics card AMD"], // A3
			["Intel Motherboard"], // A4
			["AMD Processor"] // A5
		];

		let range = ws.getRange4(0, 0, 4, 0);
		range.fillData(testData);

		// Additional value for formula reference
		let referenceData = [
			["Intel"] // B1: value for reference
		];
		ws.getRange4(0, 1).fillData(referenceData);

		// Test 1: Using plain text
		let textRule = new AscCommonExcel.CConditionalFormattingRule();
		textRule.asc_setType(Asc.c_oAscCFType.containsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("2F75B5");
		let fillColor = getRgbColor("BDD7EE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		textRule.asc_setDxf(xfs);
		textRule.asc_setContainsText("Intel"); // Plain text
		textRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([textRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for text search
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);
		let compiledStyle5 = ws.getCompiledStyle(4, 0);

		let rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		let rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 contains 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't contain 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 contains 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), false, "Cell A5 doesn't contain 'Intel' text");


		// Test 2: Using cell reference formula
		let formulaRule = new AscCommonExcel.CConditionalFormattingRule();
		formulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("006400");
		fillColor = getRgbColor("C6EFCE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		formulaRule.asc_setDxf(xfs);
		formulaRule.asc_setContainsText("=B1"); // Formula reference
		formulaRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([formulaRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for formula reference
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);
		compiledStyle5 = ws.getCompiledStyle(4, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		//TODO!
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 contains value from B1 (Intel)");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't contain value from B1");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 contains value from B1 (Intel)");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), false, "Cell A5 doesn't contain value from B1");

		// Test 3: Using more complex formula
		// Change reference data
		referenceData = [
			["AMD"] // B1: changed value
		];
		ws.getRange4(0, 1).fillData(referenceData);

		let complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		fillColor = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=UPPER(B1)"); // Formula with function
		complexFormulaRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([complexFormulaRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for complex formula
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);
		compiledStyle5 = ws.getCompiledStyle(4, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), false, "Cell A2 doesn't contain 'AMD'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), true, "Cell A3 contains 'AMD'");
		//TODO!
		//assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), false, "Cell A4 doesn't contain 'AMD'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), true, "Cell A5 contains 'AMD'");

		clearData(0, 0, 5, 5);

		// Test 4
		testData = [
			["test"],//A1
			["test"],//A2
			["test"],//A3
			["test"],//A4
			["test"]//A5
		];

		range = ws.getRange4(0, 0, 4, 0);
		range.fillData(testData);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor1 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor1);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=test");
		complexFormulaRule.asc_setLocation("$A$1");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor2 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor2);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=\"test\"");
		complexFormulaRule.asc_setLocation("$A$2");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor3 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor3);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("test");
		complexFormulaRule.asc_setLocation("$A$3");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor4 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor4);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("\"test\"");
		complexFormulaRule.asc_setLocation("$A$4");

		api.asc_setCF([complexFormulaRule]);

		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 4)]));

		// Check that styles are applied correctly for complex formula
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor1, rgbColor1), false, "formula + text without quotes");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor2, rgbColor2), true, "formula + text with quotes");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor3, rgbColor3), true, "text without quote");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor4, rgbColor4), false, "text with quotes");

		// Clean up data after tests
		clearData(0, 0, 5, 5);
	});

	QUnit.test('Conditional formatting: rule formula with CELL("protect")', function (assert) {
		// A1 keeps the default format (no own xfs), A2 is unlocked, A3 is bold but has no protection set
		ws.getRange4(0, 0).fillData([["1"], ["2"], ["3"]]);
		ws.getRange2("A2").setLocked(false);
		ws.getRange2("A3").setBold(true);

		let a1HasOwnFormat = true;
		ws._getCellNoEmpty(0, 0, function (cell) {
			a1HasOwnFormat = !!(cell && cell.xfs);
		});
		assert.strictEqual(a1HasOwnFormat, false, "A1 has no own format");
		let a3Locked;
		ws._getCellNoEmpty(2, 0, function (cell) {
			a3Locked = cell && cell.xfs ? cell.xfs.getLocked() : undefined;
		});
		assert.strictEqual(a3Locked, null, "A3 has its own format without a protection entry");

		// "Highlight unlocked cells"
		let rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		let xfs = new Asc.asc_CellXfs();
		let fillColor = getRgbColor("C6EFCE");
		xfs.asc_setFillColor(fillColor);
		rule.asc_setDxf(xfs);
		rule.asc_setValue1('=NOT(CELL("protect",A1))');
		rule.asc_setLocation("$A$1:$A$3");

		api.asc_setCF([rule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 2)]));

		let error = null;
		let compiledStyle1, compiledStyle2, compiledStyle3;
		try {
			compiledStyle1 = ws.getCompiledStyle(0, 0);
			compiledStyle2 = ws.getCompiledStyle(1, 0);
			compiledStyle3 = ws.getCompiledStyle(2, 0);
		} catch (e) {
			error = e;
		}
		assert.strictEqual(error && error.toString(), null, "compiling the style does not recurse");

		let rgbColor1 = compiledStyle1 && compiledStyle1.fill && compiledStyle1.fill.bg();
		let rgbColor2 = compiledStyle2 && compiledStyle2.fill && compiledStyle2.fill.bg();
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), false, "locked A1 is not highlighted");
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill && compiledStyle3.fill.bg();
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "unlocked A2 is highlighted");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "bold A3 without a protection entry is locked");

		// Clean up data after tests
		clearData(0, 0, 1, 2);
	});

	QUnit.test('Conditional formatting: duplicate priorities are renumbered on open', function (assert) {
		let rules = [1, 1, 2].map(function (priority) {
			let rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.priority = priority;
			ws.addConditionalFormattingRule(rule);
			return rule;
		});

		AscCommonExcel.InitOpenManager.prototype.PostLoadPrepareConditionalFormatting.call(null, wb);

		let modelRules = ws.getConditionalFormattingRules();
		let othersWithPriority = Object.keys(modelRules).filter(function (id) {
			return modelRules[id] !== rules[1] && modelRules[id].priority === rules[1].priority;
		});
		assert.strictEqual(rules[0].priority, 1, "the first rule keeps its priority");
		assert.strictEqual(rules[2].priority, 2, "a unique priority is kept");
		assert.ok(rules[1].priority > 2, "the duplicate gets a priority above the highest one");
		assert.strictEqual(othersWithPriority.length, 0, "the new priority is unique on the sheet");

		rules.forEach(function (rule) {
			delete modelRules[rule.id];
		});
	});

	QUnit.module("Conditional formatting");
});
