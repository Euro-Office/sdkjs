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
	wsView.setSelection = function (range) {
		ws.selectionRange.ranges = [range.clone(true)];
	};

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

	// Fills H1:H5 by dragging a source of 1 and 2 at one end of it
	function fillOneTwo(area) {
		ws.getRange2("H1:H5").cleanAll();
		if (FILL_DOWN === area) {
			ws.getRange4(0, 7).fillData([["1"], ["2"]]);
			fillVertically("H1:H2", area, 4);
		} else {
			ws.getRange4(3, 7).fillData([["1"], ["2"]]);
			fillVertically("H4:H5", area, 0);
		}
		return values("H1:H5").join();
	}

	// Fill > Down or Up in a range with one number at the start or end
	function fillMenu(ref, type) {
		const range = ws.getRange2(ref);
		const bbox = range.getBBox0();
		range.cleanAll();
		ws.getCell3("fillDown" === type ? bbox.r1 : bbox.r2, bbox.c1).setValue("5");
		select(ref);
		wsView.applySeriesSettings(Asc.c_oAscFillType[type]);
		return values(ref).join();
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
		return startSolver("A1:B1", constraints);
	}

	function startSolver(variables, constraints) {
		const params = api.asc_GetSolverParams();
		params.asc_resetAll();
		params.asc_setObjectiveFunction("Sheet1!$A$2");
		params.asc_setOptimizeResultTo(AscCommonExcel.c_oAscOptimizeTo.max);
		params.asc_setChangingCells("Sheet1!" + ws.getRange2(variables).getBBox0().getAbsName());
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
		return values(variables)[0].split("|").map(function (value) {
			return Number(value).toFixed(2);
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

	QUnit.test("Fill continues a series unless it crosses filtered rows", function (assert) {
		ws.getRange4(0, 0).fillData([["Key"], ["show"], ["show"], ["hide"], ["show"], ["show"]]);
		applyFilter();
		ws.getRange4(19, 7).fillData([["1"], ["2"]]);
		fillVertically("H20:H21", FILL_DOWN, 23);
		assert.strictEqual(values("H20:H24").join(), "1,2,3,4,5", "down, outside the filter");
		fillVertically("H23:H24", FILL_UP, 19);
		assert.strictEqual(values("H20:H24").join(), "1,2,3,4,5", "up, outside the filter");

		assert.strictEqual(fillOneTwo(FILL_DOWN), "1,1,1,,1", "down, across the hidden row");
		assert.strictEqual(fillOneTwo(FILL_UP), "2,2,2,1,2", "up, across the hidden row");

		ws.setRowHidden(false, 0, 5);
		assert.ok(ws.isApplyFilterBySheet(), "the filter is still applied");
		assert.strictEqual(fillOneTwo(FILL_DOWN), "1,2,3,4,5", "down, no hidden rows");
		assert.strictEqual(fillOneTwo(FILL_UP), "-2,-1,0,1,2", "up, no hidden rows");
		ws.setRowHidden(true, 3, 3);

		assert.strictEqual(fillMenu("H20:H23", "fillDown"), "5,5,5,5", "Fill > Down copies a number");
		assert.strictEqual(fillMenu("H20:H23", "fillUp"), "5,5,5,5", "Fill > Up copies a number");
		assert.strictEqual(fillMenu("H1:H5", "fillDown"), "5,5,5,,5", "Fill > Down across the hidden row");
		assert.strictEqual(fillMenu("H1:H5", "fillUp"), "5,5,5,,5", "Fill > Up across the hidden row");
	});

	QUnit.test("Fill from merged cells with an applied filter", function (assert) {
		ws.getRange4(0, 0).fillData([["Key"], ["show"], ["show"], ["hide"], ["show"], ["show"]]);
		applyFilter();
		[["H20:H21", 23, "H20:H24", "m,,m,,m"], ["H1:H2", 5, "H1:H6", "m,,m,,,m"]].forEach(function (data) {
			const source = ws.getRange2(data[0]);
			source.setValue("m");
			source.merge();
			fillVertically(data[0], FILL_DOWN, data[1]);
			assert.strictEqual(values(data[2]).join(), data[3], data[0]);
			ws.getRange2(data[2]).unmerge();
		});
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

	QUnit.test("Solver finds the variables wherever they are used", function (assert) {
		const limits = [["=A1+3*B1", "<=", "5"], ["=4*A1+2*B1", "<=", "11"]];
		assert.strictEqual(solve("=9*B1+A1", limits), "0.00,1.67", "other order in the objective");
		assert.strictEqual(solve("=3*A1+2*B1", [["=3*B1+A1", "<=", "5"], limits[1]]), "2.30,0.90", "other order in a constraint");
		assert.strictEqual(solve("=A1+A1+9*B1", limits), "0.00,1.67", "variable used twice");
		assert.strictEqual(solve("=2*B1", limits), "0.00,1.67", "variable missing from the objective");
		ws.getRange2("D1").setValue("=A1+3*B1");
		ws.getRange2("D2").setValue("=3*A1+2*B1");
		assert.strictEqual(solve("=3*A1+2*B1", [["=D1", "<=", "5"], limits[1]]), "2.30,0.90", "constraint through a cell");
		assert.strictEqual(solve("=D2", limits), "2.30,0.90", "objective through a cell");
	});

	QUnit.test("Solver fills empty variable cells", function (assert) {
		// Cells of a column that never held a value
		ws.getRange2("BA1").setValue("1");
		ws.getRange2("A2").setValue("=3*BA1+2*BB1");
		ws.getRange2("A3").setValue("=BA1+3*BB1");
		ws.getRange2("A4").setValue("=4*BA1+2*BB1");
		assert.strictEqual(startSolver("BA1:BB1", [["", "<=", "5"], ["", "<=", "11"]]), "2.30,0.90");
		ws.getRange2("BA1:BB1").cleanAll();
	});

	QUnit.test("Solver reads all formulas in one pass over the variables", function (assert) {
		const setValue = AscCommonExcel.Range.prototype.setValue;
		let calls = 0;
		AscCommonExcel.Range.prototype.setValue = function () {
			calls += this.bbox.isEqual(ws.getRange2("A1").bbox) ? 1 : 0;
			return setValue.apply(this, arguments);
		};
		const count = function (constraints) {
			calls = 0;
			solve("=3*A1+2*B1", constraints);
			return calls;
		};
		const limit = ["=A1+3*B1", "<=", "5"];
		const single = count([limit]);
		const many = count([limit, limit, limit, limit]);
		AscCommonExcel.Range.prototype.setValue = setValue;
		assert.strictEqual(many, single, "variables are not set again for every constraint");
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

	QUnit.test("Hyperlink info of shapes is marked", function (assert) {
		const link = new AscCommonWord.ParaHyperlink();
		link.SetValue("https://example.com/");
		const controller = {
			getTargetDocContent: function () {
				return {GetSelectedElementsInfo: function () {
					return {GetMath: noop};
				}};
			},
			getParagraphTextPr: function () {
				return new AscCommonWord.CTextPr();
			},
			getParagraphParaPr: noop,
			getTheme: noop,
			GetSelectedText: noop,
			getDrawingProps: function () {
				return {};
			},
			getHyperlinkInfo: function () {
				return link;
			}
		};
		let selectedShapes = [];
		const view = Object.create(wsView);
		view._isFrozenAnchor = function () {
			return {result: false};
		};
		view.objectRender = {
			controller: controller,
			checkCursorPlaceholder: noop,
			checkCursorDrawingObject: function () {
				return {id: "shape", hyperlink: link};
			},
			getSelectedGraphicObjects: function () {
				return selectedShapes;
			},
			getGraphicSelectionType: noop
		};
		const isMarked = function (info) {
			return info.hyperlink["asc_getHyperlinkUrl"]() === "https://example.com/" && info.hyperlink["asc_getIsFromShape"]();
		};
		assert.ok(isMarked(view.getCursorTypeFromXY(0, 0)), "under the mouse");
		assert.ok(isMarked(view._getSelectionInfoObject()), "in the selected text");

		selectedShapes = [{getCNvProps: function () {
			return {hlinkClick: {id: "https://example.com/"}};
		}}];
		controller.getTargetDocContent = controller.getParagraphTextPr = controller.getHyperlinkInfo = noop;
		assert.ok(isMarked(view._getSelectionInfoObject()), "on the selected shape");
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
