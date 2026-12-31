/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function () {
	const noop = function () {};
	const WorkbookView = AscCommonExcel.WorkbookView.prototype;
	const WorksheetView = AscCommonExcel.WorksheetView.prototype;

	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype.onEndLoadFile = noop;
	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = noop;
	['_calcMaxDigitWidth', '_init', 'showWorksheet', 'recalculateDrawingObjects', 'restoreFocus', 'drawWorksheet',
		'updateTargetForCollaboration', '_onInputMessage'].forEach(function (name) {
		WorkbookView[name] = noop;
	});
	['_init', 'updateRanges', '_autoFitColumnsWidth', 'cleanSelection', '_drawSelection', '_scrollToRange', 'draw',
		'_prepareDrawingObjects', '_initCellsArea', 'getZoom', '_prepareCellTextMetricsCache', '_updateVisibleColsCount',
		'_calcActiveCellOffset', 'getSelectionShape', 'getCellCoord'].forEach(function (name) {
		WorksheetView[name] = noop;
	});
	WorksheetView.getSelectionInfo = function () {
		return new AscCommonExcel.asc_CCellInfo();
	};
	Asc.ReadDefTableStyles = noop;

	const api = new Asc.spreadsheet_api({'id-view': 'editor_sdk'});
	api.FontLoader = {LoadDocumentFonts: noop};
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();
	api._onEndLoadSdk();
	api.isOpenOOXInBrowser = false;
	api.OpenDocumentFromBin(null, AscCommon.getEmpty());
	api.initCollaborativeEditing({});
	api.wb = new AscCommonExcel.WorkbookView(api.wbModel, api.controller, api.handlers, api.HtmlElement,
		api.topLineEditorElement, api, api.collaborativeEditing, api.fontRenderingMode);
	const wsView = api.wb.getWorksheet(0);
	const ws = api.wbModel.aWorksheets[0];

	const range = function (ref) {
		return AscCommonExcel.g_oRangeCache.getAscRange(ref).clone();
	};
	const fill = function (ref, value) {
		ws.getRange2(ref).setValue(value);
	};

	/** What asc_onSetAFDialog gives the interface for column B of the filter or table */
	function openDropdown(tableIndex) {
		let options = null;
		const handlers = wsView.handlers;
		wsView.handlers = {trigger: function (name, value) {
			if ("setAutoFiltersDialog" === name) {
				options = value;
			}
		}};
		wsView.af_setDialogProp({id: undefined === tableIndex ? null : tableIndex, colId: 1});
		wsView.handlers = handlers;
		return options;
	}

	QUnit.module("asc_onSelectionChanged: co-editing refresh", function (hooks) {
		let marks;
		const onSelectionChanged = function (info) {
			marks.push(info.asc_getIsCoEditingRefresh());
		};
		hooks.beforeEach(function () {
			marks = [];
			api.asc_registerCallback("asc_onSelectionChanged", onSelectionChanged);
		});
		hooks.afterEach(function () {
			api.asc_unregisterCallback("asc_onSelectionChanged", onSelectionChanged);
		});

		QUnit.test("a selection change of the user is not marked", function (assert) {
			api.wb._onWSSelectionChanged();
			assert.deepEqual(marks, [false]);
		});

		QUnit.test("a lock or a save is marked", function (assert) {
			api.wb._onWSSelectionChanged(true);
			assert.deepEqual(marks, [true]);
		});

		QUnit.test("an event sent while other users' changes are applied is marked", function (assert) {
			api.wbModel.bCollaborativeChanges = true;
			api.wb._onWSSelectionChanged();
			api.wbModel.bCollaborativeChanges = false;
			assert.deepEqual(marks, [true]);
		});

		QUnit.test("the update after applying other users' changes is marked", function (assert) {
			const loaded = api.isDocumentLoadComplete;
			api.isDocumentLoadComplete = true;
			// drawing recalculates the changed ranges, which sends the event again
			WorkbookView.drawWorksheet = function () {
				this._onWSSelectionChanged();
			};
			api._onUpdateAfterApplyChanges();
			WorkbookView.drawWorksheet = noop;
			api.isDocumentLoadComplete = loaded;
			assert.deepEqual(marks, [true, true]);

			api.wb._onWSSelectionChanged();
			assert.deepEqual(marks, [true, true, false], "a selection change after it is not marked");
		});

		QUnit.test("the update after autosave took other users' changes is marked", function (assert) {
			const real = api.collaborativeEditing;
			const fast = AscCommon.CollaborativeEditing.Is_Fast;
			const clearMarks = AscCommon.CollaborativeEditing.Clear_CollaborativeMarks;
			const returns = function (value) {
				return function () { return value; };
			};
			api.collaborativeEditing = api.CollaborativeEditing = {
				Is_Fast: returns(false), Is_SingleUser: returns(false), getFast: returns(true),
				getCollaborativeEditing: returns(false), haveOtherChanges: returns(true), applyChanges: noop, sendChanges: noop
			};
			AscCommon.CollaborativeEditing.Is_Fast = returns(false);
			AscCommon.CollaborativeEditing.Clear_CollaborativeMarks = noop;
			AscCommon.History.Clear();
			api._autoSaveInner();
			AscCommon.CollaborativeEditing.Is_Fast = fast;
			AscCommon.CollaborativeEditing.Clear_CollaborativeMarks = clearMarks;
			api.collaborativeEditing = api.CollaborativeEditing = real;
			assert.deepEqual(marks, [true]);
		});

		QUnit.test("the mark does not outlive its event", function (assert) {
			api.wb._onWSSelectionChanged(true);
			assert.strictEqual(api.asc_getCellInfo().asc_getIsCoEditingRefresh(), false);
		});
	});

	/** What the interface asks after other users' changes were applied */
	function isActual(options) {
		api.wb.refreshAfterCoEditing(noop);
		return api.asc_isAutoFilterOptionsActual(options);
	}

	QUnit.module("asc_isAutoFilterOptionsActual", function (hooks) {
		hooks.beforeEach(function () {
			["Name", "a", "b", "c", "d"].forEach(function (name, row) {
				fill("A" + (row + 1), name);
				fill("B" + (row + 1), row ? "g" + row % 2 : "Group");
			});
			ws.autoFilters.addAutoFilter(null, range("A1:B5"));
		});
		hooks.afterEach(function () {
			ws.sheetProtection = null;
			ws.AutoFilter = null;
			ws.TableParts = [];
			ws.removeRows(0, 20);
			ws.removeCols(0, 20);
		});

		QUnit.test("nothing changed, or a change outside the filter", function (assert) {
			const options = openDropdown();
			assert.strictEqual(isActual(options), true, "nothing changed");
			fill("F20", "x");
			assert.strictEqual(isActual(options), true, "cell outside the filter");
		});

		QUnit.test("choices the user made in the dropdown do not count", function (assert) {
			const options = openDropdown();
			options.asc_getValues()[0].asc_setVisible(false);
			options.asc_getFilterObj().asc_setType(Asc.c_oAscAutoFilterTypes.CustomFilters);
			assert.strictEqual(isActual(options), true);
		});

		QUnit.test("a value changed in the filtered column", function (assert) {
			const options = openDropdown();
			fill("B3", "changed");
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("a value renamed in every row that has it", function (assert) {
			const options = openDropdown();
			fill("B2", "g7");
			fill("B4", "g7");
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("numbers changed to text that looks the same", function (assert) {
			fill("B2:B5", "5");
			const options = openDropdown();
			assert.strictEqual(options.asc_getIsTextFilter(), false, "number filter");
			ws.getRange2("B2:B5").setNumFormat("@");
			fill("B2:B5", "5");
			assert.strictEqual(openDropdown().asc_getIsTextFilter(), true, "text filter");
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("mostly dates changed to mostly numbers with the same values", function (assert) {
			fill("B2:B5", "5");
			fill("B2:B4", "1/2/2026");
			const options = openDropdown();
			assert.strictEqual(options.asc_getIsDateFilter(), true, "date filter");
			ws.getRange2("B3:B4").setNumFormat("General");
			fill("B3:B4", "5");
			assert.strictEqual(openDropdown().asc_getIsDateFilter(), false, "number filter");
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("another choice applied to the same column", function (assert) {
			const applyOnly = function (index) {
				const options = openDropdown();
				options.asc_getValues().forEach(function (value, i) {
					value.asc_setVisible(i === index);
				});
				options.asc_getFilterObj().asc_setType(Asc.c_oAscAutoFilterTypes.Filters);
				ws.autoFilters.applyAutoFilter(options, range("B1"));
			};
			applyOnly(0);
			const options = openDropdown();
			assert.strictEqual(isActual(options), true, "same choice");
			applyOnly(1);
			assert.strictEqual(isActual(options), false, "other choice");
		});

		QUnit.test("another condition, sort, colour or header with the same values", function (assert) {
			const applyCondition = function (type, condition) {
				const options = openDropdown();
				options.asc_getFilterObj().asc_setType(type);
				options.asc_getFilterObj().asc_setFilter(condition);
				ws.autoFilters.applyAutoFilter(options, range("B1"));
			};
			const contains = function (text) {
				const filters = new Asc.CustomFilters();
				filters.asc_setCustomFilters([new Asc.CustomFilter(Asc.c_oAscCustomAutoFilter.contains, text)]);
				return filters;
			};
			applyCondition(Asc.c_oAscAutoFilterTypes.CustomFilters, contains("g"));
			let options = openDropdown();
			assert.strictEqual(isActual(options), true, "same condition");
			applyCondition(Asc.c_oAscAutoFilterTypes.CustomFilters, contains("1"));
			assert.strictEqual(isActual(options), false, "other condition");

			options = openDropdown();
			fill("B1", "Renamed");
			assert.strictEqual(isActual(options), false, "header");

			options = openDropdown();
			ws.getRange2("B3").setFillColor(AscCommonExcel.createRgbColor(255, 0, 0));
			assert.strictEqual(isActual(options), false, "cell colour");

			options = openDropdown();
			ws.AutoFilter.SortState = new AscCommonExcel.SortState();
			ws.AutoFilter.SortState.SortConditions = [new AscCommonExcel.SortCondition()];
			ws.AutoFilter.SortState.SortConditions[0].Ref = range("B2:B5");
			assert.strictEqual(isActual(options), false, "sort");
		});

		QUnit.test("reads the column once per update, and not in the middle of one", function (assert) {
			const getOptions = ws.autoFilters.getAutoFiltersOptions;
			const options = openDropdown();
			let reads = 0;
			ws.autoFilters.getAutoFiltersOptions = function () {
				reads++;
				return getOptions.apply(this, arguments);
			};
			api.asc_isAutoFilterOptionsActual(options);
			assert.strictEqual(reads, 0, "a lock or a save after opening");

			fill("B3", "changed");
			api.wbModel.bCollaborativeChanges = true;
			assert.strictEqual(isActual(options), true, "changes half applied");
			api.wbModel.bCollaborativeChanges = false;
			assert.strictEqual(reads, 0);
			assert.strictEqual(api.asc_isAutoFilterOptionsActual(options), false, "changes applied");
			assert.strictEqual(reads, 1);
			assert.strictEqual(api.asc_isAutoFilterOptionsActual(options), false, "asked again");

			const reopened = openDropdown();
			reads = 0;
			isActual(reopened);
			api.asc_isAutoFilterOptionsActual(reopened);
			assert.strictEqual(reads, 1, "a second event of the same update");
			delete ws.autoFilters.getAutoFiltersOptions;
		});

		QUnit.test("a row with a known value added under the filter", function (assert) {
			const options = openDropdown();
			fill("B6", "g1");
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("a column inserted before the filter", function (assert) {
			const options = openDropdown();
			ws.insertColsBefore(0, 1);
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("a row of the same group hidden by another column's filter", function (assert) {
			const options = openDropdown();
			ws.setRowHidden(true, 1, 1);
			ws.setRowHidden(true, 3, 3);
			assert.strictEqual(isActual(options), false);
			ws.setRowHidden(false, 1, 3);
		});

		QUnit.test("the filter was removed", function (assert) {
			const options = openDropdown();
			ws.AutoFilter = null;
			assert.strictEqual(isActual(options), false);
		});

		QUnit.test("filtering was forbidden by sheet protection", function (assert) {
			const options = openDropdown();
			ws.getSheetProtection = function () { return true; };
			assert.strictEqual(isActual(options), false);
			delete ws.getSheetProtection;
		});

		QUnit.test("a table, also after its index changed", function (assert) {
			ws.AutoFilter = null;
			ws.autoFilters.addAutoFilter("TableStyleMedium2", range("A1:B5"));
			const options = openDropdown(0);
			assert.strictEqual(isActual(options), true, "nothing changed");
			fill("H1", "Other");
			ws.autoFilters.addAutoFilter("TableStyleMedium2", range("H1:H3"));
			ws.TableParts.reverse();
			assert.strictEqual(isActual(options), true, "another table comes first");
			ws.TableParts = [];
			assert.strictEqual(isActual(options), false, "the table is gone");
		});

		QUnit.test("options without a remembered state", function (assert) {
			assert.strictEqual(isActual(new Asc.AutoFiltersOptions()), false, "pivot filter");
			assert.strictEqual(isActual(null), false, "no options");
		});
	});
});
