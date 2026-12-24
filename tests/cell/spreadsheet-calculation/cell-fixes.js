/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {
	const noop = function () {};
	const accept = function () {
		arguments[arguments.length - 1](true);
	};

	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype._loadFonts = function (fonts, callback) {
		callback();
	};
	["_calcMaxDigitWidth", "_init", "_onWSSelectionChanged", "showWorksheet", "recalculateDrawingObjects",
		"restoreFocus"].forEach(function (name) {
		AscCommonExcel.WorkbookView.prototype[name] = noop;
	});
	["_init", "_autoFitColumnsWidth", "cleanSelection", "_drawSelection", "_scrollToRange", "draw",
		"_prepareDrawingObjects", "_initCellsArea", "getZoom", "_prepareCellTextMetricsCache",
		"_updateVisibleColsCount", "_calcActiveCellOffset"].forEach(function (name) {
		AscCommonExcel.WorksheetView.prototype[name] = noop;
	});
	["_isLockedCells", "_isLockedAll"].forEach(function (name) {
		AscCommonExcel.WorksheetView.prototype[name] = accept;
	});
	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = noop;
	Asc.ReadDefTableStyles = noop;

	const api = new Asc.spreadsheet_api({"id-view": "editor_sdk"});
	api.FontLoader = {LoadDocumentFonts: noop};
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
	api.wbModel.handlers.add("getLockDefNameManagerStatus", function () {
		return true;
	});
	const wsView = api.wb.getWorksheet(0);
	wsView.handlers = api.handlers;
	wsView.objectRender = new AscFormat.DrawingObjects();
	const ws = api.wbModel.aWorksheets[0];

	const FILL_DOWN = 3;
	const FILL_UP = 1;

	function values(ref) {
		const range = ws.getRange2(ref);
		const bbox = range.getBBox0();
		const res = [];
		for (let r = bbox.r1; r <= bbox.r2; ++r) {
			const row = [];
			for (let c = bbox.c1; c <= bbox.c2; ++c)
				row.push(ws.getCell3(r, c).getValue());
			res.push(row.join("|"));
		}
		return res;
	}

	function select(ref) {
		ws.selectionRange.ranges = [ws.getRange2(ref).getBBox0().clone()];
	}

	function selected() {
		return ws.selectionRange.getLast().getName();
	}

	// Shows all rows of A1:A6 except the ones whose first column holds "hide"
	function applyFilter() {
		select("A1");
		ws.autoFilters.addAutoFilter(null, ws.selectionRange.getLast());
		const options = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		options.values.forEach(function (value) {
			value.asc_setVisible(value.asc_getText() !== "hide");
		});
		options.filter.asc_setType(Asc.c_oAscAutoFilterTypes.Filters);
		ws.autoFilters.applyAutoFilter(options);
	}

	function fillVertically(from, area, toRow) {
		select(from);
		const bbox = ws.selectionRange.getLast();
		wsView.fillHandleArea = area;
		wsView.fillHandleDirection = 1;
		wsView.activeFillHandle = FILL_DOWN === area
			? new Asc.Range(bbox.c1, bbox.r1, bbox.c2, toRow)
			: new Asc.Range(bbox.c2, bbox.r2, bbox.c1, toRow);
		wsView.applyFillHandle(0, 0, false);
	}

	function removeDuplicates(ref) {
		select(ref);
		const bbox = ws.selectionRange.getLast();
		const props = new Asc.CRemoveDuplicatesProps(wsView);
		props.selection = bbox.clone();
		props._newSelection = bbox.clone();
		props.generateColumnList();
		wsView.setRemoveDuplicates(props);
	}

	// Maximises A2 by changing A1:B1, returns the found values
	function solve(objective, constraints) {
		ws.getRange4(0, 0).fillData([["7", "9"], [objective]].concat(constraints.map(function (constraint) {
			return [constraint[0]];
		})));
		const params = api.asc_GetSolverParams();
		params.asc_resetAll();
		params.asc_setObjectiveFunction("Sheet1!$A$2");
		params.asc_setOptimizeResultTo(AscCommonExcel.c_oAscOptimizeTo.max);
		params.asc_setChangingCells("Sheet1!$A$1:$B$1");
		constraints.forEach(function (constraint, index) {
			params.asc_addConstraint(index + 1, {
				cellRef: "Sheet1!$A$" + (index + 3),
				operator: AscCommonExcel.c_oAscOperator[constraint[1]],
				constraint: constraint[2]
			});
		});
		params.asc_setVariablesNonNegative(true);
		params.asc_setSolvingMethod(AscCommonExcel.c_oAscSolvingMethod.simplexLP);
		api.asc_StartSolver(params);
		api.asc_CloseSolver(true);
		return ["A1", "B1"].map(function (ref) {
			return Number(ws.getRange2(ref).getValue()).toFixed(2);
		}).join();
	}

	QUnit.module("Spreadsheet editor fixes", {
		afterEach: function () {
			ws.autoFilters.deleteAutoFilter(new Asc.Range(0, 0, 0, 0));
			ws.setRowHidden(false, 0, 30);
			ws.getRange2("A1:J30").cleanAll();
		}
	});

	QUnit.test("Fill with an applied filter takes every selected column", function (assert) {
		const data = [
			["Key", "Text", "Number", "Empty"],
			["show", "a", "1", ""],
			["show", "b", "2", ""],
			["hide", "c", "3", ""],
			["show", "d", "4", ""],
			["show", "e", "5", ""]
		];
		ws.getRange4(0, 0).fillData(data);
		applyFilter();

		fillVertically("B2:D2", FILL_DOWN, 5);
		assert.deepEqual(values("B2:D6"), ["a|1|", "a|1|", "c|3|", "a|1|", "a|1|"], "down, hidden row untouched");
		assert.strictEqual(selected(), "B2:D6", "the filled range is selected");
		AscCommon.History.Undo();
		assert.deepEqual(values("B2:D6"), ["a|1|", "b|2|", "c|3|", "d|4|", "e|5|"], "undo");
		AscCommon.History.Redo();
		assert.deepEqual(values("B2:D6"), ["a|1|", "a|1|", "c|3|", "a|1|", "a|1|"], "redo");
		AscCommon.History.Undo();

		fillVertically("B6:D6", FILL_UP, 1);
		assert.deepEqual(values("B2:D6"), ["e|5|", "e|5|", "c|3|", "e|5|", "e|5|"], "up, hidden row untouched");
		assert.strictEqual(selected(), "B2:D6", "the filled range is selected");
	});

	QUnit.test("Remove duplicates with values named like object members", function (assert) {
		["filter", "length", "constructor", "toString", "__proto__", "hasOwnProperty"].forEach(function (name) {
			ws.getRange4(0, 0).fillData([[name, "1"], [name, "2"], ["x", "1"], [name, "1"]]);
			try {
				removeDuplicates("A1:B4");
			} catch (e) {
				AscCommon.History.EndTransaction();
				assert.ok(false, name + ": " + e.message);
			}
			assert.deepEqual(values("A1:B4"), [name + "|1", name + "|2", "x|1", "|"], name);
			ws.getRange2("A1:B4").cleanAll();
		});
	});

	QUnit.test("Solver reads formulas with constants and zero coefficients", function (assert) {
		const limits = [["=A1+3*B1", "<=", "5"], ["=4*A1+2*B1", "<=", "11"]];
		assert.strictEqual(solve("=3*A1+2*B1", limits), "2.30,0.90", "coefficients only");
		assert.strictEqual(solve("=3*A1+2*B1-100", limits), "2.30,0.90", "constant in the objective");
		assert.strictEqual(solve("=3*A1+2*B1", [["=A1+3*B1+1", "<=", "6"], limits[1]]), "2.30,0.90", "constant with <=");
		assert.strictEqual(solve("=0-A1-B1", [["=A1+2", ">=", "6"], ["=B1-1", ">=", "4"]]), "4.00,5.00", "constant with >=");
		assert.strictEqual(solve("=3*A1+2*B1", [["=4*A1+0*B1", "<=", "8"], ["=A1+B1", "<=", "5"]]), "2.00,3.00", "zero coefficient");
	});

	QUnit.test("Gradient stop without a color survives saving", function (assert) {
		const fill = new AscCommonExcel.Fill();
		fill.gradientFill = new AscCommonExcel.GradientFill();
		[null, AscCommonExcel.createRgbColor(255, 0, 0)].forEach(function (color, position) {
			const stop = new AscCommonExcel.GradientStop();
			stop.position = position;
			stop.color = color;
			fill.gradientFill.stop.push(stop);
		});
		ws.getRange2("A1").setFill(fill);

		const GRADIENT_STOP_COLOR = 14;
		const autoColor = [GRADIENT_STOP_COLOR, 3, 0, 0, 0, 1, AscCommon.c_oSerPropLenType.Byte, AscCommon.c_oSer_ColorType.Auto];
		const data = Array.from(new AscCommonExcel.BinaryFileWriter(api.wbModel).Write(true));
		assert.ok(("," + data.join() + ",").includes("," + autoColor.join() + ","), "written as automatic color");
	});

	QUnit.test("Deleting a drawing drops the cached preview pages", function (assert) {
		const shape = new AscFormat.CShape();
		shape.setBDeleted(false);
		shape.setWorksheet(ws);
		shape.addToDrawingObjects();
		shape.drawingBase.worksheet = wsView;
		const stale = function () {
			wsView.pagesModeData = {printPages: []};
		};

		AscCommon.History.Create_NewPoint();
		stale();
		shape.deleteDrawingBase();
		assert.strictEqual(wsView.pagesModeData, null, "delete");
		stale();
		AscCommon.History.Undo();
		assert.strictEqual(ws.Drawings.length, 1, "the drawing is back");
		assert.strictEqual(wsView.pagesModeData, null, "undo");
		stale();
		AscCommon.History.Redo();
		assert.strictEqual(ws.Drawings.length, 0, "the drawing is deleted again");
		assert.strictEqual(wsView.pagesModeData, null, "redo");
	});

	QUnit.test("Border hit area grows with the pixel ratio", function (assert) {
		const ratio = AscCommon.AscBrowser.retinaPixelRatio;
		const view = Object.create(wsView);
		view._getColLeft = view._getRowTop = function (index) {
			return index * 100;
		};
		const visible = new Asc.Range(0, 0, 10, 10);
		const hit = function (distance) {
			return view._hitInRange(new Asc.Range(1, 1, 2, 2), AscCommonExcel.selectionLineType.Selection, visible,
				100 - distance, 200, 0, 0);
		};
		AscCommon.AscBrowser.retinaPixelRatio = 1;
		assert.ok(hit(2) && !hit(3), "2 pixels at 100%");
		AscCommon.AscBrowser.retinaPixelRatio = 2;
		assert.ok(hit(4) && !hit(5), "4 pixels at 200%");
		AscCommon.AscBrowser.retinaPixelRatio = ratio;
	});

	QUnit.test("Hyperlink of a shape is marked", function (assert) {
		const link = new Asc.asc_CHyperlink();
		assert.strictEqual(link["asc_getIsFromShape"](), false, "cell hyperlink by default");
		link["asc_setIsFromShape"](true);
		assert.strictEqual(link.clone()["asc_getIsFromShape"](), true, "kept on clone");
	});

	QUnit.test("Download as while changes are being saved", function (assert) {
		const downloadAs = api.downloadAs;
		let calls = 0;
		api.downloadAs = function () {
			calls++;
		};
		api.advancedOptionsAction = AscCommon.c_oAscAdvancedOptionsAction.None;
		const canSave = api.canSave;
		api.canSave = false;
		api.asc_DownloadAs(new Asc.asc_CDownloadOptions());
		assert.strictEqual(calls, 1, "starts while a save is running");
		api.incrementCounterLongAction();
		api.asc_DownloadAs(new Asc.asc_CDownloadOptions());
		api.decrementCounterLongAction();
		assert.strictEqual(calls, 1, "does not start during a blocking action");
		api.canSave = canSave;
		api.downloadAs = downloadAs;
	});
});
