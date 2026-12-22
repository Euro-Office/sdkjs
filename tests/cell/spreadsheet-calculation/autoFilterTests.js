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
	AscCommonExcel.WorksheetView.prototype._onUpdateFormatTable = function () {
	};
	AscCommonExcel.WorksheetView.prototype.setSelection = function () {
	};
	AscCommonExcel.WorksheetView.prototype.draw = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareDrawingObjects = function () {
	};
	AscCommonExcel.WorksheetView.prototype._reinitializeScroll = function () {
	};
	AscCommonExcel.WorksheetView.prototype.getZoom = function () {
	};
	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	Asc.ReadDefTableStyles = function () {
	};
	cDate.prototype.getCurrentDate = function () {
		return new cDate(2023, 4, 15, 0, 0, 0);
	};


	var api = new Asc.spreadsheet_api({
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
	var wb = api.wbModel;
	wb.handlers.add("getSelectionState", function () {
		return null;
	});
	wb.handlers.add("getLockDefNameManagerStatus", function () {
		return true;
	});
	api.wb.cellCommentator = new AscCommonExcel.CCellCommentator({
		model: api.wbModel.aWorksheets[0],
		collaborativeEditing: null,
		draw: function () {
		},
		handlers: {
			trigger: function () {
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
	const getRangeWithData = function (ws, data) {
		let range = ws.getRange4(0, 0);

		range.fillData(data);
		ws.selectionRange.ranges = [getRange(0, 0, 0, 0)];

		return ws;
	};
	const createDynamicFilter = function (ws, filterType, colId) {
		// Initialization filter option and dynamic filter
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: colId, id: null});
		let dynamicFilter = new Asc.DynamicFilter();

		// Imitate choose filter option
		dynamicFilter.asc_setType(filterType);
		dynamicFilter.init(getRange(0, 0, 0, 0));
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.DynamicFilter);
		autoFiltersOptions.filter.asc_setFilter(dynamicFilter);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);

		return ws.autoFilters;
	};

	const createCustomFilter = function (colId, aProps, and) {
		//apply filter
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: colId, id: null});
		let customFilters = new Asc.CustomFilters();
		customFilters.And = !!and;
		if (aProps && aProps.length) {
			for (let i = 0; i < aProps.length; i++) {
				let customFilter = new Asc.CustomFilter();
				customFilter.Operator = aProps[i].operator;
				customFilter.Val = aProps[i].val;
				if (!customFilters.CustomFilters) {
					customFilters.CustomFilters = [];
				}
				customFilters.CustomFilters.push(customFilter);
			}
		}

		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.CustomFilters);
		autoFiltersOptions.filter.asc_setFilter(customFilters);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
	};

	const clearData = function (c1, r1, c2, r2) {
		ws.autoFilters.deleteAutoFilter(getRange(0, 0, 0, 0));
		ws.removeRows(r1, r2, false);
		ws.removeCols(c1, c2);
	};

	const setFilterOptionsVisible = function (autoFiltersOptions, aVal, bDate) {
		if (aVal && autoFiltersOptions) {
			for (let i = 0; i < aVal.length; i++) {
				for (let j = 0; j < autoFiltersOptions.values.length; j++) {
					let elem = autoFiltersOptions.values[j];
					if (bDate && elem.year === aVal[i].year && elem.month === aVal[i].month && elem.day === aVal[i].day
						&& elem.hour === aVal[i].hour && elem.minute === aVal[i].minute) {
						elem.asc_setVisible(aVal[i].visible);
						elem.asc_setDateTimeGrouping(aVal[i].dateTimeGrouping);
						break;
					} else if (elem.text === aVal[i].text) {
						elem.asc_setVisible(aVal[i].visible);
						break;
					}
				}
			}
		}
	};

	const checkFilterRef = function (assert, r1, c1, r2, c2) {
		assert.strictEqual(ws.AutoFilter.Ref.r1, r1, 'Check start point row filter range');
		assert.strictEqual(ws.AutoFilter.Ref.c1, c1, 'Check start point column filter range');
		assert.strictEqual(ws.AutoFilter.Ref.r2, r2, 'Check finish point row filter range');
		assert.strictEqual(ws.AutoFilter.Ref.c2, c2, 'Check finish point column filter range');
	};

	const checkHiddenRows = function (assert, data, oHiddenRows, descPrefix) {
		if (!descPrefix) {
			descPrefix = "";
		}
		for (let i = 0; i < data.length; i++) {
			assert.strictEqual(ws.getRowHidden(i), !!oHiddenRows[i], descPrefix + 'Value ' + data[i] + ' must ' + (oHiddenRows[i] ? " " : " not ") + 'be hidden');
		}
	};

	QUnit.test("Test: \"simple tests\"", function (assert) {
		let testData = [
			["test1", "test2"],
			["", "44851"],
			["closed", ""],
			["closed", ""],
			["d", "44852"],
			["closed", ""],
			["", "44851"],
			["", "44851"],
			["closed", "44851"]
		];

		let range = ws.getRange4(0, 0);
		range.fillData(testData);
		ws.selectionRange.ranges = [getRange(0, 0, 0, 0)];
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		checkFilterRef(assert, 0, 0, 8, 1);

		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.values[0].asc_setVisible(false);//hide "closed"
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);

		//2,3,5,8 hidden
		assert.strictEqual(ws.getRowHidden(1), false, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(2), true, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(3), true, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(4), false, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(5), true, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(6), false, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(7), false, "check filter hidden values");
		assert.strictEqual(ws.getRowHidden(8), true, "check filter hidden values");

		autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 1, id: null});
		autoFiltersOptions.values[0].asc_setVisible(false);//hide "44851"
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);

		assert.strictEqual(ws.getRowHidden(1), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(2), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(3), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(4), false, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(5), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(6), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(7), true, "check filter hidden values_2");
		assert.strictEqual(ws.getRowHidden(8), true, "check filter hidden values_2");

		ws.setRowHidden(false, 0, 8);

		assert.strictEqual(ws.getRowHidden(1), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(2), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(3), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(4), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(5), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(6), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(7), false, "check hidden row");
		assert.strictEqual(ws.getRowHidden(8), false, "check hidden row");

		autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 1, id: null});
		autoFiltersOptions.values[0].asc_setVisible(false);//hide "44851"
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);

		assert.strictEqual(ws.getRowHidden(1), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(2), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(3), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(4), false, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(5), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(6), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(7), true, "check filter hidden values_3");
		assert.strictEqual(ws.getRowHidden(8), true, "check filter hidden values_3");

		//Clearing data of sheet
		clearData(0, 0, 1, 8);
	});
	QUnit.test('Test: "Date Filter - Today"', function (assert) {
		const testData = [
			['Dates'],
			['45060'], // 14.05.2023
			['45061'], // 15.05.2023 today
			['45062'] // 16.05.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 3, 0);

		// Imitate choosing filter "Today"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.today, 0);

		// Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 14.05.2023 yesterday must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 15.05.2023 today must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), true, 'Value 16.05.2023 tomorrow must be hidden');

		// Clearing data of sheet
		clearData(0, 0, 0, 3);
	});
	QUnit.test('Test: "Date Filter - Yesterday"', function (assert) {
		const testData = [
			['Dates'],
			['45059'], // 13.05.2023
			['45060'], // 14.05.2023
			['45061'] // 15.05.2023 today
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 3, 0);

		// Imitate choosing filter "Yesterday"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.yesterday, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 13.05.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 14.05.2023 yesterday must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), true, 'Value 15.05.2023 today must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 3);
	});
	QUnit.test('Test: "Date Filter - Tomorrow"', function (assert) {
		const testData = [
			['Dates'],
			['45061'], // 15.05.2023 today
			['45062'], // 16.05.2023
			['45063'] // 17.05.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 3, 0);

		// Imitate choosing filter "Tomorrow"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.tomorrow, 0);

		//Checking work of filter

		assert.strictEqual(ws.getRowHidden(1), true, 'Value 15.05.2023 today must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 16.05.2023 tomorrow must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), true, 'Value 17.05.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 3);
	});
	QUnit.test('Test: "Date Filter - This week"', function (assert) {
		const testData = [
			['Dates'],
			['45059'], // 13.05.2023 - 6 day of week
			['45060'], // 14.05.2023 - 0 day of week
			['45061'], // 15.05.2023 - 1 day of week
			['45062'], // 16.05.2023 - 2 day of week
			['45063'], // 17.05.2023 - 3 day of week
			['45064'], // 18.05.2023 - 4 day of week
			['45065'], // 19.05.2023 - 5 day of week
			['45066'], // 20.05.2023 - 6 day of week
			['45067']  // 21.05.2023 - 0 day of week
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);

		// Imitate choosing filter "This week"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.thisWeek, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 13.05.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 14.05.2023 yesterday must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 15.05.2023 today must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), false, 'Value 16.05.2023 tomorrow must not be hidden');
		assert.strictEqual(ws.getRowHidden(5), false, 'Value 17.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(6), false, 'Value 18.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(7), false, 'Value 19.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(8), false, 'Value 20.05.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(9), true, 'Value 21.05.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 9);
	});
	QUnit.test('Test: "Date Filter - Next week"', function (assert) {
		const testData = [
			['Dates'],
			['45066'], // 20.05.2023 - 6 day of week
			['45067'], // 21.05.2023 - 0 day of week
			['45068'], // 22.05.2023 - 1 day of week
			['45069'], // 23.05.2023 - 2 day of week
			['45070'], // 24.05.2023 - 3 day of week
			['45071'], // 25.05.2023 - 4 day of week
			['45072'], // 26.05.2023 - 5 day of week
			['45073'], // 27.05.2023 - 6 day of week
			['45074']  // 28.05.2023 - 0 day of week
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);

		// Imitate choosing filter "Next week"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.nextWeek, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 20.05.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 21.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 22.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), false, 'Value 23.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(5), false, 'Value 24.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(6), false, 'Value 25.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(7), false, 'Value 26.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(8), false, 'Value 27.05.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(9), true, 'Value 28.05.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 9);
	});
	QUnit.test('Test: "Date Filter - Last week"', function (assert) {
		const testData = [
			['Dates'],
			['45052'], // 06.05.2023 - 6 day of week
			['45053'], // 07.05.2023 - 0 day of week
			['45054'], // 08.05.2023 - 1 day of week
			['45055'], // 09.05.2023 - 2 day of week
			['45056'], // 10.05.2023 - 3 day of week
			['45057'], // 11.05.2023 - 4 day of week
			['45058'], // 12.05.2023 - 5 day of week
			['45059'], // 13.05.2023 - 6 day of week
			['45060']  // 14.05.2023 - 0 day of week
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);

		// Imitate choosing filter "Last week"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.lastWeek, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 06.05.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 07.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 08.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), false, 'Value 09.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(5), false, 'Value 10.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(6), false, 'Value 11.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(7), false, 'Value 12.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(8), false, 'Value 13.05.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(9), true, 'Value 14.04.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 9);
	});
	QUnit.test('Test: "Date Filter - Last month"', function (assert) {
		const testData = [
			['Dates'],
			['45016'], // 31.03.2023
			['45017'], // 01.04.2023
			['45046'], // 30.04.2023
			['45047']  // 01.05.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Last month"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.lastMonth, 0);


		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.03.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.04.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.04.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.05.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - This month"', function (assert) {
		const testData = [
			['Dates'],
			['45046'], // 30.04.2023
			['45047'], // 01.05.2023
			['45077'], // 31.05.2023
			['45078'] // 01.06.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "This month"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.thisMonth, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.04.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.05.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.05.2023 yesterday not must be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.06.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Next month"', function (assert) {
		const testData = [
			['Dates'],
			['45077'], // 31.05.2023
			['45078'], // 01.06.2023
			['45107'], // 30.06.2023
			['45108']  // 01.07.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Next month"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.nextMonth, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.05.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.06.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.06.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.07.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Next quarter"', function (assert) {
		const testData = [
			['Dates'],
			['45107'], // 30.06.2023
			['45108'], // 01.07.2023
			['45199'], // 30.09.2023
			['45200']  // 01.10.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Next quarter"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.nextQuarter, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.06.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.07.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.09.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.10.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - This quarter"', function (assert) {
		const testData = [
			['Dates'],
			['45016'], // 31.03.2023
			['45017'], // 01.04.2023
			['45107'], // 30.06.2023
			['45108'] // 01.07.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "This quarter"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.thisQuarter, 0);

		//Checking work of filter

		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.03.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.04.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.06.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.07.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Last quarter"', function (assert) {
		const testData = [
			['Dates'],
			['44926'], // 31.12.2022
			['44927'], // 01.01.2023
			['45016'], // 31.03.2023
			['45017']  // 01.04.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Last quarter"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.lastQuarter, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2022 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.03.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.04.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - This year"', function (assert) {
		const testData = [
			['Dates'],
			['44926'], // 31.12.2022
			['44927'], // 01.01.2023
			['45291'], // 31.12.2023
			['45292']  // 01.01.2024

		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "В этом году"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.thisYear, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2022 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2023 yesterday must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.12.2023 today must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.01.2024 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Next year"', function (assert) {
		const testData = [
			['Dates'],
			['45291'], // 31.12.2023
			['45292'], // 01.01.2024
			['45657'], // 31.12.2025
			['45658'] // 01.01.2025
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Next year"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.nextYear, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2023 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2024 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.12.2024 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.01.2025 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Last year"', function (assert) {
		const testData = [
			['Dates'],
			['44561'], // 31.12.2021
			['44562'], // 01.01.2022
			['44926'], // 31.12.2022
			['44927'] // 01.01.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "В прошлом году"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.lastYear, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2021 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2022 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.12.2022 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.01.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4);
	});
	QUnit.test('Test: "Date Filter - Year to date"', function (assert) {
		const testData = [
			['Dates'],
			['44926'], // 31.12.2022
			['44927'], // 01.01.2023
			['45061'], // 15.05.2023
			['45062'] // 16.05.2023
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Year to Date"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.yearToDate, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2022 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2023 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 15.05.2023 must not be hidden');
		//TODO
		//assert.strictEqual(ws.getRowHidden(4), true, 'Value 16.05.2023 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	/*
		Cases with years 1900-1920 for filters "All Dates in the Period" don't work correct because dates move on 1-2 days
		 if you use method getDateFromExcel() for excelDate values.
		e.g.
		01.01.1900 (excelDate: 0) -> 30.12.1899
		01.01.1901 (excelDate: 366) -> 31.12.1900
		01.01.1910 (excelDate: 3653) -> 31.12.1909
		...
		01.01.1920 (excelDate: 7306) -> 01.01.1920
	*/
	QUnit.test('Test: "Date Filter - All Dates in the Period -> January"', function (assert) {
		const testData = [
			['Dates'],
			['36890'], // 30.12.2000
			['36891'], // 31.12.2000
			['36526'], // 01.01.2000
			['36556'], // 31.01.2000
			['36557'], // 01.02.2000
			['36558'] // 02.02.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 6, 0);

		// Imitate choosing filter "January"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m1, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.12.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), true, 'Value 31.12.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 01.01.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), false, 'Value 31.01.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(5), true, 'Value 01.02.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(6), true, 'Value 02.02.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 6)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> February"', function (assert) {

		const testData = [
			['Dates'],
			['36556'], // 31.01.2000
			['36557'], // 01.02.2000
			['36584'], // 28.02.2000
			['36586']  // 01.03.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "February"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m2, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.01.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.02.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 28.02.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.03.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> March"', function (assert) {
		const testData = [
			['Dates'],
			['36584'], // 28.02.2000
			['36586'], // 01.03.2000
			['36616'], // 31.03.2000
			['36617']  // 01.04.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "March"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m3, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 28.02.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.03.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.03.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.04.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> April"', function (assert) {
		const testData = [
			['Dates'],
			['36616'], // 31.03.2000
			['36617'], // 01.04.2000
			['36646'], // 30.04.2000
			['36647']  // 01.05.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "April"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m4, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.03.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.04.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.04.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.05.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> May"', function (assert) {
		const testData = [
			['Dates'],
			['36646'], // 30.04.2000
			['36647'], // 01.05.2000
			['36677'], // 31.05.2000
			['36678']  // 01.06.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "May"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m5, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.04.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.05.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.05.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.06.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> June"', function (assert) {
		const testData = [
			['Dates'],
			['36677'], // 31.05.2000
			['36678'], // 01.06.2000
			['36707'], // 30.06.2000
			['36708']  // 01.07.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "June"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m6, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.05.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.06.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.06.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.07.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> July"', function (assert) {
		const testData = [
			['Dates'],
			['36707'], // 30.06.2000
			['36708'], // 01.07.2000
			['36738'], // 31.07.2000
			['36739']  // 01.08.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "July"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m7, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.06.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.07.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.07.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.08.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> August"', function (assert) {
		const testData = [
			['Dates'],
			['36738'], // 31.07.2000
			['36739'], // 01.08.2000
			['36769'], // 31.08.2000
			['36770'] // 01.09.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "August"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m8, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.07.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.08.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.08.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.09.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> September"', function (assert) {
		const testData = [
			['Dates'],
			['36769'], // 31.08.2000
			['36770'], // 01.09.2000
			['36799'], // 30.09.2000
			['36800'], // 01.10.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "September"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m9, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.08.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.09.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.09.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.10.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> October"', function (assert) {
		const testData = [
			['Dates'],
			['36799'], // 30.09.2000
			['36800'], // 01.10.2000
			['36830'], // 31.10.2000
			['36831']  // 01.11.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "October"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m10, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.09.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.10.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.10.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.11.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> November"', function (assert) {
		const testData = [
			['Dates'],
			['36830'], // 31.10.2000
			['36831'], // 01.11.2000
			['36860'], // 30.11.2000
			['36861']  // 01.12.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "November"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m11, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.10.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.11.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.11.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.12.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> December"', function (assert) {
		const testData = [
			['Dates'],
			['36860'], // 30.11.2000
			['36861'], // 01.12.2000
			['36891'], // 31.12.2000
			['36526']  // 01.01.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "December"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.m12, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.11.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.12.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.12.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.01.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> Quarter 1"', function (assert) {
		const testData = [
			['Dates'],
			['36891'], // 31.12.2000
			['36526'], // 01.01.2000
			['36616'], // 31.03.2000
			['36617']  // 01.04.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Quarter 1"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.q1, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.12.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.01.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.03.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.04.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> Quarter 2"', function (assert) {
		const testData = [
			['Dates'],
			['36616'], // 31.03.2000
			['36617'], // 01.04.2000
			['36707'], // 30.06.2000
			['36708']  // 01.07.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Quarter 2"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.q2, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 31.03.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.04.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.06.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.07.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> Quarter 3"', function (assert) {
		const testData = [
			['Dates'],
			['36707'], // 30.06.2000
			['36708'], // 01.07.2000
			['36799'], // 30.09.2000
			['36800']  // 01.10.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Quarter 3"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.q3, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.06.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.07.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 30.09.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.10.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});
	QUnit.test('Test: "Date Filter - All Dates in the Period -> Quarter 4"', function (assert) {
		const testData = [
			['Dates'],
			['36799'], // 30.09.2000
			['36800'], // 01.10.2000
			['36891'], // 31.12.2000
			['36526']  // 01.01.2000
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, getRange(0, 0, 0, 0));

		// Check data range
		checkFilterRef(assert, 0, 0, 4, 0);

		// Imitate choosing filter "Quarter 4"
		ws.autoFilters = createDynamicFilter(ws, Asc.c_oAscDynamicAutoFilter.q4, 0);

		//Checking work of filter
		assert.strictEqual(ws.getRowHidden(1), true, 'Value 30.09.2000 must be hidden');
		assert.strictEqual(ws.getRowHidden(2), false, 'Value 01.10.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(3), false, 'Value 31.12.2000 must not be hidden');
		assert.strictEqual(ws.getRowHidden(4), true, 'Value 01.01.2000 must be hidden');

		//Clearing data of sheet
		clearData(0, 0, 0, 4)
	});

	QUnit.test('Test: "Simple date filter apply"', function (assert) {
		const testData = [
			['Dates'],
			['20000'],
			['test1'],
			['50000'],
			['2/11/1930'],
			['test2'],
			['2/4/2237'],
			['3/4/2237'],
			['8/20/1994'],
			['6/16/1909']
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		let range = getRange(0, 0, 0, 0);
		ws.autoFilters.addAutoFilter(null, range);

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);

		//apply filter
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		setFilterOptionsVisible(autoFiltersOptions, [{text: "20000", visible: false}, {
			text: "test1",
			visible: false
		}, {text: "2/11/1930", visible: false}]);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1, "2": 1, "4": 1});
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		setFilterOptionsVisible(autoFiltersOptions, [{text: "2/4/2237", visible: false}, {
			text: "3/4/2237",
			visible: false
		}]);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);

		//Checking work of filter
		checkHiddenRows(assert, testData, {"6": 1, "7": 1});

		//Clearing data of sheet
		clearData(0, 0, 0, 9)
	});

	QUnit.test('Test: "Date filter apply"', function (assert) {

		const testData = [
			['Dates'],
			['9/26/1902 2:24'],
			['9/26/1902 2:52'],
			['9/26/1902 3:07'],
			['6/22/1905 0:00'],
			['3/18/1908 0:00'],
			['12/13/1910 0:00'],
			['6/22/1905 2:24'],
			['6/22/1905 4:48'],
			['6/22/1905 7:12']
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		let range = getRange(0, 0, 0, 0);
		ws.autoFilters.addAutoFilter(null, range);

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);

		//apply filter
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		//9/26/2002 2:24:00
		let aChangedVal = [{
			year: 1902,
			month: 9 - 1,
			day: 26,
			hour: 2,
			minute: 24,
			visible: false,
			dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour
		}];
		aChangedVal.push({
			year: 1902,
			month: 9 - 1,
			day: 26,
			hour: 2,
			minute: 52,
			visible: true,
			dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupMinute
		});
		aChangedVal.push({
			year: 1902,
			month: 9 - 1,
			day: 26,
			hour: 3,
			minute: 7,
			visible: true,
			dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour
		});

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1}, " data filter apply ");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		aChangedVal = [{
			val: 2000.3,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 7,
			minute: 12,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.2,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 4,
			minute: 48,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.1,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 1000.13,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 3,
			minute: 7,
			second: 12,
			dateTimeGrouping: 6
		}, {
			val: 1000.12,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 52,
			second: 48,
			dateTimeGrouping: 6
		}, {
			val: 1000.1,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}];

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"4": 1, "7": 1, "8": 1, "9": 1}, " data filter apply 2");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		aChangedVal = [{
			val: 4000,
			visible: true,
			isDateFormat: true,
			year: 1910,
			month: 11,
			day: 13,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 3000,
			visible: true,
			isDateFormat: true,
			year: 1908,
			month: 2,
			day: 18,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.3,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 7,
			minute: 12,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.2,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 4,
			minute: 48,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.1,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 1000.13,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 3,
			minute: 7,
			second: 12,
			dateTimeGrouping: 2
		}, {
			val: 1000.12,
			visible: false,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 52,
			second: 48,
			dateTimeGrouping: 2
		}, {
			val: 1000.1,
			visible: false,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 2
		}];

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1, "2": 1, "4": 1, "7": 1, "8": 1 ,"9": 1}, " data filter apply 3");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		aChangedVal = [{
			val: 4000,
			visible: true,
			isDateFormat: true,
			year: 1910,
			month: 11,
			day: 13,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 3000,
			visible: true,
			isDateFormat: true,
			year: 1908,
			month: 2,
			day: 18,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.3,
			visible: true,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 7,
			minute: 12,
			second: 0,
			dateTimeGrouping: 2
		}, {
			val: 2000.2,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 4,
			minute: 48,
			second: 0,
			dateTimeGrouping: 2
		}, {
			val: 2000.1,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 2
		}, {
			val: 2000,
			visible: false,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 2
		}, {
			val: 1000.13,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 3,
			minute: 7,
			second: 12,
			dateTimeGrouping: 6
		}, {
			val: 1000.12,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 52,
			second: 48,
			dateTimeGrouping: 6
		}, {
			val: 1000.1,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}];

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"4": 1, "7": 1, "8": 1}, " data filter apply 4");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		aChangedVal = [{
			val: 4000,
			visible: true,
			isDateFormat: true,
			year: 1910,
			month: 11,
			day: 13,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 3000,
			visible: false,
			isDateFormat: true,
			year: 1908,
			month: 2,
			day: 18,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.3,
			visible: true,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 7,
			minute: 12,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.2,
			visible: true,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 4,
			minute: 48,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000.1,
			visible: true,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 2000,
			visible: true,
			isDateFormat: true,
			year: 1905,
			month: 5,
			day: 22,
			hour: 0,
			minute: 0,
			second: 0,
			dateTimeGrouping: 6
		}, {
			val: 1000.13,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 3,
			minute: 7,
			second: 12,
			dateTimeGrouping: 6
		}, {
			val: 1000.12,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 52,
			second: 48,
			dateTimeGrouping: 6
		}, {
			val: 1000.1,
			visible: true,
			isDateFormat: true,
			year: 1902,
			month: 8,
			day: 26,
			hour: 2,
			minute: 24,
			second: 0,
			dateTimeGrouping: 6
		}];

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"5": 1}, " data filter apply 4");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//Clearing data of sheet
		clearData(0, 0, 0, 9)
	});

	QUnit.test('Test: "Date filter apply - hour/minute :00 edge case"', function (assert) {
		// Regression test for bug: filtering by hour=10 (datetimegroupHour) or minute=0
		// (datetimegroupMinute) was broken — cells at exactly HH:00 were excluded because
		// convertDateGroupItemToRange built the start range at HH:01 instead of HH:00.
		//
		// Data (row index in comments):
		//   row 1: 10/22/2020 10:00  — hour=10, minute=0  (should match hour=10 AND minute=0 filter)
		//   row 2: 10/22/2020 10:30  — hour=10, minute=30 (should match hour=10 filter but NOT minute=0)
		//   row 3: 10/22/2020 11:00  — hour=11, minute=0  (should NOT match hour=10, but matches minute=0)
		//   row 4: 10/22/2020 09:59  — hour=9,  minute=59 (should NOT match hour=10 or minute=0)
		//
		// month field below is 0-indexed (as returned by parseDate / getUTCMonth):
		//   October = 9

		const testData = [
			['Dates'],
			['10/22/2020 10:00'],
			['10/22/2020 10:30'],
			['10/22/2020 11:00'],
			['10/22/2020 9:59']
		];

		ws = getRangeWithData(ws, testData);
		let range = getRange(0, 0, 0, 0);
		ws.autoFilters.addAutoFilter(null, range);
		checkFilterRef(assert, 0, 0, 4, 0);

		// --- Test 1: filter by hour=10 (datetimegroupHour=2) ---
		// Mark rows 3 (11:00) and 4 (9:59) as NOT visible; rows 1 and 2 stay visible with grouping=Hour.
		// setFilterOptionsVisible matches by year/month(0-based)/day/hour/minute.
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		let aChangedVal = [
			// row 1: 10:00 — visible, grouped by hour
			{ year: 2020, month: 9, day: 22, hour: 10, minute: 0,  visible: true,  dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour },
			// row 2: 10:30 — visible, grouped by hour (same hour=10 bucket)
			{ year: 2020, month: 9, day: 22, hour: 10, minute: 30, visible: true,  dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour },
			// row 3: 11:00 — hidden
			{ year: 2020, month: 9, day: 22, hour: 11, minute: 0,  visible: false, dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour },
			// row 4:  9:59 — hidden
			{ year: 2020, month: 9, day: 22, hour: 9,  minute: 59, visible: false, dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupHour }
		];
		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		// rows 3 (11:00) and 4 (9:59) must be hidden; header row 0 and rows 1,2 visible
		checkHiddenRows(assert, testData, {"3": 1, "4": 1}, " hour=10 filter: rows with 11:00 and 9:59 hidden");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		// --- Test 2: filter by minute=0 (datetimegroupMinute=3) ---
		// Rows 1 (10:00) and 3 (11:00) visible (minute=0); rows 2 (10:30) and 4 (9:59) hidden.
		autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		aChangedVal = [
			// row 1: 10:00 — visible, minute=0
			{ year: 2020, month: 9, day: 22, hour: 10, minute: 0,  visible: true,  dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupMinute },
			// row 2: 10:30 — hidden
			{ year: 2020, month: 9, day: 22, hour: 10, minute: 30, visible: false, dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupMinute },
			// row 3: 11:00 — visible, minute=0
			{ year: 2020, month: 9, day: 22, hour: 11, minute: 0,  visible: true,  dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupMinute },
			// row 4:  9:59 — hidden
			{ year: 2020, month: 9, day: 22, hour: 9,  minute: 59, visible: false, dateTimeGrouping: Asc.EDateTimeGroup.datetimegroupMinute }
		];
		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		// rows 2 (10:30) and 4 (9:59) must be hidden
		checkHiddenRows(assert, testData, {"2": 1, "4": 1}, " minute=0 filter: rows with 10:30 and 9:59 hidden");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		clearData(0, 0, 0, 4);
	});

	QUnit.test('Test: "Custom date filter apply"', function (assert) {
		const testData = [
			['Dates'],
			['20000'],
			['test1'],
			['50000'],
			['2/11/1930'],
			['test2'],
			['2/4/2237'],
			['6/2/1906'],
			['8/20/1994'],
			['6/16/1909']
		];

		// Imitate filling rows with data, selection data range and add filter
		let range = getRange(0, 0, 0, 0);
		ws = getRangeWithData(ws, testData);
		ws.autoFilters.addAutoFilter(null, range);

		// Check data range
		checkFilterRef(assert, 0, 0, 9, 0);


		//***Before***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isLessThan, val: "8/20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "3": 1, "5": 1, "6": 1, "8": 1}, " Before: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***After***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isGreaterThan, val: "6500"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "5": 1, "7": 1, "9": 1}, " After: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***After or equal***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isGreaterThanOrEqualTo, val: "6/16/1909"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "5": 1, "7": 1}, " After or equal: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***Before or equal***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isLessThanOrEqualTo, val: "6/16/1909"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"8": 1
		}, " Before or equal: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***Between***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isGreaterThanOrEqualTo, val: "6/16/1909"},
			{operator: Asc.c_oAscCustomAutoFilter.isLessThanOrEqualTo, val: "8/20/1994"}], true);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "3": 1, "5": 1, "6": 1, "7": 1}, " Between: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.isGreaterThanOrEqualTo, val: "6/16/1909"},
			{operator: Asc.c_oAscCustomAutoFilter.isLessThanOrEqualTo, val: "8/20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "5": 1}, " Between: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***equals***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.equals, val: "20000"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " equals1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		//equals === only value with format
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.equals, val: "8/20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"9": 1
		}, " equals2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.equals, val: "34566"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " equals3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***doesNotEqual***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotEqual, val: "20000"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1}, " doesNotEqual1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotEqual, val: "8/20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"8": 1}, " doesNotEqual2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotEqual, val: "34566"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"8": 1}, " doesNotEqual3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***begin with***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.beginsWith, val: "200"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " begin with1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.beginsWith, val: "8/20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " begin with2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.beginsWith, val: "tes"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1, "3": 1, "4": 1, "6": 1, "7": 1, "8": 1, "9": 1}, " begin with3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***end with***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.endsWith, val: "000"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " end with1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.endsWith, val: "20/1994"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " end with2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.endsWith, val: "st2"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " end with2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***does not begin with***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotBeginWith, val: "200"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {}, " does not begin with1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotBeginWith, val: "8/20"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {}, " does not begin with2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotBeginWith, val: "tes"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "5": 1}, " does not begin with3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//contains
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.contains, val: "200"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " contains1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.contains, val: "8/20"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {
			"1": 1,
			"2": 1,
			"3": 1,
			"4": 1,
			"5": 1,
			"6": 1,
			"7": 1,
			"8": 1,
			"9": 1
		}, " contains2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.contains, val: "es"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"1": 1, "3": 1, "4": 1, "6": 1, "7": 1, "8": 1, "9": 1}, " contains3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);


		//***does not contains***
		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotContain, val: "200"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {}, " does not contains1: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotContain, val: "8/20"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {}, " does not contains2: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		createCustomFilter(0, [{operator: Asc.c_oAscCustomAutoFilter.doesNotContain, val: "tes"}]);
		//Checking work of filter
		checkHiddenRows(assert, testData, {"2": 1, "5": 1}, " does not contains3: ");
		//clean filter
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		//Clearing data of sheet
		clearData(0, 0, 0, 9)
	});

	QUnit.test('Test: "Combine filter apply"', function (assert) {
		//TODO need check
		const testData = [
			['Dates'],
			['text1'],
			['text1'],
			['5/20/2020 0:00:00'],
			['6/20/2020 0:00:00'],
			['6/21/2020 0:00:00'],
			['6/22/2020 0:00:00'],
			['6/22/2020 10:00:00'],
			['6/22/2020 11:00:00'],
			['6/23/2020 11:10:00'],
			['6/24/2020 11:15:00'],
			['6/24/2020 11:20:10'],
			['6/24/2020 11:20:20'],
			['555']
		];

		// Imitate filling rows with data, selection data range and add filter
		ws = getRangeWithData(ws, testData);
		let range = getRange(0, 0, 0, 0);
		ws.autoFilters.addAutoFilter(null, range);

		// Check data range
		checkFilterRef(assert, 0, 0, 13, 0);

		//apply filter
		let autoFiltersOptions = ws.autoFilters.getAutoFiltersOptions(ws, {colId: 0, id: null});
		autoFiltersOptions.filter.asc_setType(c_oAscAutoFilterTypes.Filters);
		//may exclude
		let aChangedVal = [{val:44006.472453703704,visible:true,isDateFormat:true,year:2020,month:5,day:24,hour:11,minute:20,second:20,dateTimeGrouping:4},{val:44006.472337962965,visible:true,isDateFormat:true,year:2020,month:5,day:24,hour:11,minute:20,second:10,dateTimeGrouping:4},{val:44006.46875,visible:true,isDateFormat:true,year:2020,month:5,day:24,hour:11,minute:15,second:0,dateTimeGrouping:4},{val:44005.46527777778,visible:true,isDateFormat:true,year:2020,month:5,day:23,hour:11,minute:10,second:0,dateTimeGrouping:4},{val:44004.458333333336,visible:true,isDateFormat:true,year:2020,month:5,day:22,hour:11,minute:0,second:0,dateTimeGrouping:4},{val:44004.416666666664,visible:true,isDateFormat:true,year:2020,month:5,day:22,hour:10,minute:0,second:0,dateTimeGrouping:4},{val:44004,visible:true,isDateFormat:true,year:2020,month:5,day:22,hour:0,minute:0,second:0,dateTimeGrouping:4},{val:44003,visible:true,isDateFormat:true,year:2020,month:5,day:21,hour:0,minute:0,second:0,dateTimeGrouping:4},{val:44002,visible:true,isDateFormat:true,year:2020,month:5,day:20,hour:0,minute:0,second:0,dateTimeGrouping:4},{val:43971,visible:false,isDateFormat:true,year:2020,month:4,day:20,hour:0,minute:0,second:0,dateTimeGrouping:4},{val:555,visible:true,isDateFormat:false},{val:"text1",visible:true,isDateFormat:false}]

		setFilterOptionsVisible(autoFiltersOptions, aChangedVal, true);
		ws.autoFilters.applyAutoFilter(autoFiltersOptions);
		//Checking work of filter
		//checkHiddenRows(assert, testData, {"1": 1}, " combine filter apply 1");
		ws.autoFilters.isApplyAutoFilterInCell(range, true);

		clearData(0, 0, 0, 13);
	});

	QUnit.test('Test: "Open filter options"', function (assert) {
		const fOld_af_setDialogProp = wsView.af_setDialogProp;
		let oCurrentAnswer;
		wsView.af_setDialogProp = function (filterProp, tooltipPreview)
		{
			assert.deepEqual(filterProp, oCurrentAnswer, 'Check filter properties');
		}

		function select(activeR, activeC, r1, c1, r2, c2)
		{
			ws.selectionRange.ranges = [getRange(r1, c1, r2, c2)];
			ws.selectionRange.activeCell = new AscCommon.CellBase(activeR, activeC);
		}
		let testData = [
			["test1", "test2", "test3", "test4", "test5"],
			['1', '1', '1', '1', '1'],
			['1', '1', '1', '1', '1'],
			['1', '1', '1', '1', '1'],
			['1', '1', '1', '1', '1']
		];

		let range = ws.getRange4(1, 1);
		range.fillData(testData);
		ws.autoFilters.addAutoFilter(null, getRange(1, 1, 5, 1));

		select(2, 1, 2, 1, 2, 1);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 2, 2, 2, 2, 2);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 1, 1, 1, 2, 3);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		oCurrentAnswer = {id: null, colId: 0};
		select(1, 1, 1, 1, 2, 3);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		oCurrentAnswer = {id: null, colId: 1};
		select(1, 2, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		oCurrentAnswer = {id: null, colId: 2};
		select(1, 3, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');
		
		select(2, 3, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		ws.getRange3(1, 0, 1, 1).merge();
		select(1, 1, 1, 0, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');
		ws.getRange3(1, 0, 1, 1).unmerge();
		
		ws.getRange3(1, 4, 1, 5).merge();
		oCurrentAnswer = {id: null, colId: 3};
		select(1, 4, 1, 4, 1, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');
		ws.getRange3(1, 4, 1, 5).unmerge();

		ws.getRange3(1, 5, 1, 6).merge();
		oCurrentAnswer = {id: null, colId: 4};
		select(1, 6, 1, 5, 1, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');
		ws.getRange3(1, 5, 1, 6).unmerge();

		ws.getRange3(0, 0, 1, 1).merge();
		select(1, 1, 0, 0, 1, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');
		ws.getRange3(0, 0, 1, 1).unmerge();

		ws.AutoFilter.showButton(false);
		ws.AutoFilter.getFilterColumn(0).ShowButton = true;
		ws.AutoFilter.getFilterColumn(4).ShowButton = true;

		oCurrentAnswer = {id: null, colId: 1};
		select(1, 2, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		ws.getRange3(1, 2, 1, 3).merge();
		oCurrentAnswer = {id: null, colId: 1};
		select(1, 2, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');
		ws.getRange3(1, 2, 1, 3).unmerge();

		clearData(0, 0, 5, 5);

		range = ws.getRange4(1, 1);
		range.fillData(testData);
		ws.autoFilters.addAutoFilter('TableStyleLight9', getRange(1, 1, 5, 5));

		select(2, 1, 2, 1, 2, 1);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 2, 2, 2, 2, 2);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 1, 1, 1, 2, 3);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		oCurrentAnswer = {id: 0, colId: 0};
		select(1, 1, 1, 1, 2, 3);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		oCurrentAnswer = {id: 0, colId: 1};
		select(1, 2, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		oCurrentAnswer = {id: 0, colId: 2};
		select(1, 3, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		select(2, 3, 1, 1, 2, 5);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		ws.TableParts[0].AutoFilter.showButton(false);
		ws.TableParts[0].AutoFilter.getFilterColumn(0).ShowButton = true;
		ws.TableParts[0].AutoFilter.getFilterColumn(4).ShowButton = true;

		select(1, 2, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(1, 3, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		oCurrentAnswer = {id: 0, colId: 0};
		select(1, 1, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		ws.TableParts[0].AutoFilter.showButton(true);
		ws.autoFilters.changeFormatTableInfo(ws.TableParts[0].DisplayName, Asc.c_oAscChangeTableStyleInfo.rowHeader, false);

		select(1, 1, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(1, 2, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 1, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		select(2, 2, 0, 0, 6, 6);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), false, 'Check non-opening filter options');

		ws.autoFilters.changeFormatTableInfo(ws.TableParts[0].DisplayName, Asc.c_oAscChangeTableStyleInfo.rowHeader, true);

		range = ws.getRange4(1, 8);
		range.fillData(testData);
		ws.autoFilters.addAutoFilter('TableStyleLight9', getRange(8, 1, 12, 5));

		oCurrentAnswer = {id: 1, colId: 0};
		select(1, 8, 1, 8, 2, 10);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		oCurrentAnswer = {id: 1, colId: 1};
		select(1, 9, 1, 8, 2, 12);
		assert.strictEqual(wsView.showAutoFilterOptionsFromActiveCell(), true, 'Check open filter options');

		clearData(1, 1, 5, 5);
		clearData(8, 1, 12, 5);

		wsView.af_setDialogProp = fOld_af_setDialogProp;
	});

	QUnit.module("Structured references after table columns are inserted");

	// Table U101:W104 (Prio, Points, Total = this row's Points + Prio), U107 = SUM(table[Points]);
	// then two table columns are inserted left of Points, as Insert > Table columns left does
	const insertTableColumnsBeforePoints = function () {
		ws.getRange2("U101").fillData([["Prio", "Points", "Total"], ["1", "10"], ["2", "20"], ["3", "30"]]);
		ws.autoFilters.addAutoFilter("TableStyleLight9", getRange(20, 100, 22, 103));
		const tableName = ws.autoFilters.getTablesIntersectionRange(getRange(20, 100, 20, 100))[0].DisplayName;
		["W102", "W103", "W104"].forEach(function (ref) {
			ws.getRange2(ref).setValue("=" + tableName + "[[#This Row],[Points]]+" + tableName + "[[#This Row],[Prio]]");
		});
		ws.getRange2("U107").setValue("=SUM(" + tableName + "[Points])");

		AscCommon.History.Create_NewPoint();
		ws.getRange3(100, 21, 103, 22).addCellsShiftRight();
		return tableName;
	};
	const removeTable = function () {
		ws.autoFilters.isEmptyAutoFilters(getRange(20, 100, 30, 110));
		ws.getRange3(100, 20, 110, 30).cleanAll();
	};

	QUnit.test("Renaming a header after the insert keeps the references", function (assert) {
		const tableName = insertTableColumnsBeforePoints();
		assert.strictEqual(ws.getRange2("X101").getValue(), "Points", "Points moved to X");

		ws.getRange2("V101").setValue("Extra");
		ws.checkChangeTablesContent(getRange(21, 100, 21, 100));

		assert.strictEqual(ws.getRange2("U107").getFormula(), "SUM(" + tableName + "[Points])", "Formula below the table keeps [Points]");
		assert.strictEqual(ws.getRange2("U107").getValue(), "60", "SUM of Points");
		assert.strictEqual(ws.getRange2("Y102").getFormula(), tableName + "[[#This Row],[Points]]+" + tableName + "[[#This Row],[Prio]]", "This-row formula keeps its columns");
		assert.strictEqual(ws.getRange2("Y102").getValue(), "11", "This-row formula value");

		removeTable();
	});

	// Insert 4 table columns left of the region columns; control sums sit below the table.
	// Saving replays the recorded changes on the original file (redo path); the sums must still match.
	QUnit.test("Inserted table columns keep the sums when the changes are applied again", function (assert) {
		ws.getRange2("U121").fillData([
			["Item", "Prio - North", "Points - North", "Prio - South", "Points - South", "Total"],
			["a", "1", "10", "2", "5"], ["b", "2", "20", "1", "6"], ["c", "3", "30", "3", "7"]
		]);
		ws.autoFilters.addAutoFilter("TableStyleLight9", getRange(20, 120, 25, 123));
		const tableName = ws.autoFilters.getTablesIntersectionRange(getRange(20, 120, 20, 120))[0].DisplayName;
		["Z122", "Z123", "Z124"].forEach(function (ref) {
			ws.getRange2(ref).setValue("=" + tableName + "[[#This Row],[Points - North]]+" + tableName + "[[#This Row],[Points - South]]");
		});
		const sums = {U127: "Points - North", U128: "Points - South", U129: "Total"};
		const expected = ["60", "18", "78"];
		Object.keys(sums).forEach(function (ref) {
			ws.getRange2(ref).setValue("=SUM(" + tableName + "[" + sums[ref] + "])");
		});
		const sumValues = function () {
			return Object.keys(sums).map(function (ref) { return ws.getRange2(ref).getValue(); });
		};

		// Insert > Table columns left on V:Y, recorded alone so only this step is applied again
		AscCommon.History.Clear();
		AscCommon.History.Create_NewPoint();
		ws.getRange3(120, 21, 123, 24).addCellsShiftRight();
		assert.strictEqual(ws.getRange2("Z121").getValue(), "Prio - North", "Prio - North moved to Z");
		assert.deepEqual(sumValues(), expected, "Sums after the insert");

		const changes = api.wbModel.SerializeHistory()[0];
		const recalculateDrawingObjects = api.wb.recalculateDrawingObjects;
		api.wb.recalculateDrawingObjects = function () {};
		AscCommon.History.Undo();
		assert.strictEqual(ws.getRange2("V121").getValue(), "Prio - North", "Undo restores the layout");
		api.wbModel.DeserializeHistory(changes);
		api.wb.recalculateDrawingObjects = recalculateDrawingObjects;

		assert.strictEqual(ws.getRange2("Z121").getValue(), "Prio - North", "Applied changes move Prio - North to Z");
		assert.strictEqual(ws.getRange2("U127").getFormula(), "SUM(" + tableName + "[Points - North])", "Sum keeps [Points - North]");
		assert.deepEqual(sumValues(), expected, "Sums after the changes are applied");
		ws.getRange2("AA122").setValue("15");
		assert.deepEqual(sumValues(), ["65", "18", "83"], "Sums follow an edit in the moved column");

		ws.autoFilters.isEmptyAutoFilters(getRange(20, 120, 35, 130));
		ws.getRange3(120, 20, 130, 35).cleanAll();
	});

	QUnit.module("Filters");

	// Euro-Office: table calculated-column formulas (Euro-Office/sdkjs#352)
	// Every column that would save a formula must have a parsed copy that
	// listens to edits; one without is the stale-string case. Checked at
	// every save, reported once per test.
	let calcColDeaf = [];
	QUnit.module("Table calculated-column formula", {
		afterEach: function (assert) {
			assert.deepEqual(calcColDeaf, [], "every column with a saved formula has a listening copy");
			calcColDeaf = [];
		}
	});

	const calcColHooks = AscCommonExcel.calculatedColumnFormulaHooks;
	let calcColSheetNo = 0;

	const calcColColumn = function (table, name) {
		for (let i = 0; i < table.TableColumns.length; i++) {
			if (table.TableColumns[i].Name === name) {
				return table.TableColumns[i];
			}
		}
		return null;
	};
	const calcColThisRow = function (tableName, col) {
		return tableName + "[[#This Row],[" + col + "]]";
	};
	const calcColFill = function (sheet, col, from, to, formulaForRow) {
		for (let row = from; row <= to; row++) {
			let formula = formulaForRow(row);
			sheet.getRange2(col + row).setValue(null === formula ? "" : "=" + formula);
		}
	};
	const calcColStructured = function (tableName) {
		return calcColThisRow(tableName, "Qty") + "*" + calcColThisRow(tableName, "Price");
	};
	const calcColNoFormula = function () {
		return null;
	};
	// As an open would: set the column's definition and give it its parsed copy.
	const calcColDefine = function (sheet, formula) {
		calcColColumn(sheet.TableParts[0], "Total").CalculatedColumnFormula = formula;
		calcColHooks.attachToWorkbook(wb, true);
	};
	// A table Item/Qty/Price/Note/Total on A1:E4 of a new sheet, its Total column
	// holding a calculated-column formula as if read from a file.
	const calcColSetup = function (opt_formula) {
		let sheet = wb.createWorksheet(wb.getWorksheetCount(), "CalcCol" + (++calcColSheetNo));
		let headers = ["Item", "Qty", "Price", "Note", "Total"];
		for (let i = 0; i < headers.length; i++) {
			sheet.getRange4(0, i).setValue(headers[i]);
		}
		sheet.getRange2("B2:C4").setValue("2");
		sheet.getRange2("H1").setValue("10");
		let options = new AscCommonExcel.AddFormatTableOptions();
		options.asc_setRange("A1:E4");
		options.asc_setIsTitle(true);
		sheet.autoFilters.addAutoFilter("TableStyleMedium2", sheet.getRange2("A1:E4").bbox, options);
		let tableName = sheet.TableParts[0].DisplayName;
		let formula = opt_formula ? opt_formula(tableName) :
			calcColThisRow(tableName, "Qty") + "*" + calcColThisRow(tableName, "Price") + "+$H$1";
		if (formula) {
			calcColColumn(sheet.TableParts[0], "Total").CalculatedColumnFormula = formula;
			calcColFill(sheet, "E", 2, 4, function () {
				return formula;
			});
		}
		calcColHooks.attachToWorkbook(wb, true);
		AscCommon.History.Clear();
		return {sheet: sheet, tableName: tableName, formula: formula};
	};
	// What the writer emits: the whole workbook through the binary writer and
	// reader, which also runs the open path (Workbook.init) on the copy.
	const calcColRoundTrip = function () {
		let data = new AscCommonExcel.BinaryFileWriter(wb).Write();
		let readWb = new AscCommonExcel.Workbook(undefined, undefined, false);
		readWb.DrawingDocument = wb.DrawingDocument;
		AscFormat.ExecuteNoHistory(function () {
			new AscCommonExcel.BinaryFileReader().Read(data, readWb);
		});
		return readWb;
	};
	// Text that doesn't parse at all is saved as read, so it can't listen.
	const calcColParsesInA1 = function (sheet, text) {
		let ok = false;
		AscCommonExcel.executeInR1C1Mode(false, function () {
			ok = new AscCommonExcel.parserFormula(text, null, sheet).parse();
		});
		return ok;
	};
	const calcColCheckListening = function () {
		wb.forEach(function (sheet) {
			sheet.TableParts.forEach(function (table) {
				table.TableColumns.forEach(function (column) {
					let parsed = calcColHooks.getParsed(column);
					if (column.CalculatedColumnFormula && !(parsed && parsed.isParsed && parsed.isInDependencies) &&
						calcColParsesInA1(sheet, column.CalculatedColumnFormula)) {
						calcColDeaf.push(sheet.getName() + " " + table.DisplayName + "[" + column.Name + "]");
					}
				});
			});
		});
	};
	const calcColSaved = function (sheet, opt_colName) {
		calcColCheckListening();
		let readSheet = calcColRoundTrip().getWorksheetByName(sheet.getName());
		let column = calcColColumn(readSheet.TableParts[0], opt_colName || "Total");
		return column ? column.CalculatedColumnFormula : "no such column";
	};
	const calcColRenameHeader = function (sheet, a1, val) {
		sheet.getRange2(a1).setValue(val);
		sheet.checkChangeTablesContent(sheet.getRange2(a1).bbox);
	};
	const calcColOp = function (op) {
		AscCommon.History.Create_NewPoint();
		op();
	};
	// This page doesn't stub drawing recalculation, which undo ends with.
	const calcColUndo = function () {
		let recalculateDrawingObjects = api.wb.recalculateDrawingObjects;
		api.wb.recalculateDrawingObjects = function () {
		};
		try {
			AscCommon.History.Undo();
		} finally {
			api.wb.recalculateDrawingObjects = recalculateDrawingObjects;
		}
	};

	QUnit.test("Calculated column: every wrapper is installed", function (assert) {
		let expected = {
			"Workbook": ["init"],
			"TablePart": ["removeDependencies"],
			"TableColumn": ["renameSheetCopy", "clone", "buildDependencies", "getAllFormulas", "forEachFormula", "cleanTotalsData"]
		};
		assert.deepEqual(calcColHooks.missing, [], "no upstream method missing");
		assert.strictEqual(AscCommonExcel.BinaryFileWriter[calcColHooks.wrappedMark], true, "BinaryFileWriter wrapped");
		for (let protoName in expected) {
			let proto = AscCommonExcel[protoName].prototype;
			expected[protoName].forEach(function (name) {
				assert.strictEqual(proto[name][calcColHooks.wrappedMark], true, protoName + ".prototype." + name + " wrapped");
			});
		}
	});

	QUnit.test("Calculated column: binary round trip keeps the formula", function (assert) {
		let t = calcColSetup();
		let readSheet = calcColRoundTrip().getWorksheetByName(t.sheet.getName());
		let readTable = readSheet.TableParts[0];
		let readTotal = calcColColumn(readTable, "Total");
		assert.strictEqual(readTotal.CalculatedColumnFormula, t.formula, "formula read back");
		["Item", "Qty", "Price", "Note"].forEach(function (name) {
			assert.strictEqual(calcColColumn(readTable, name).CalculatedColumnFormula, null, name + ": no formula written");
		});
		let parsed = calcColHooks.getParsed(readTotal);
		assert.ok(parsed && parsed.isInDependencies, "open builds a listening copy");

		let plain = calcColSetup(function () {
			return null;
		});
		let readPlain = calcColRoundTrip().getWorksheetByName(plain.sheet.getName()).TableParts[0];
		readPlain.TableColumns.forEach(function (column) {
			assert.strictEqual(column.CalculatedColumnFormula, null, "table without a calculated column: none written for " + column.Name);
		});

		let xlfn = calcColSetup(function (tableName) {
			return "_xlfn.IFNA(" + calcColThisRow(tableName, "Qty") + ",0)";
		});
		assert.strictEqual(calcColSaved(xlfn.sheet), xlfn.formula, "_xlfn. prefix kept");
		calcColOp(function () {
			calcColRenameHeader(xlfn.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(xlfn.sheet), "_xlfn.IFNA(" + calcColThisRow(xlfn.tableName, "Quantity") + ",0)",
			"_xlfn. prefix kept after a column rename");
	});

	// The definition is only worth saving while the cells bear it out: every
	// other way a file can end up is the one it has without this feature.
	QUnit.test("Calculated column: replaced or cleared cell formulas drop the definition", function (assert) {
		let t = calcColSetup();
		calcColFill(t.sheet, "E", 2, 4, function (row) {
			return "B" + row + "*1000";
		});
		assert.strictEqual(calcColSaved(t.sheet), null, "replaced");
		assert.strictEqual(calcColColumn(t.sheet.TableParts[0], "Total").CalculatedColumnFormula, t.formula, "saving leaves the model alone");

		let s = calcColSetup();
		calcColFill(s.sheet, "E", 2, 4, function () {
			return null;
		});
		assert.strictEqual(calcColSaved(s.sheet), null, "cleared");
	});

	QUnit.test("Calculated column: undo of a column delete doesn't save the shifted reference", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			t.sheet.removeCols(3, 3);
		});
		calcColUndo();
		assert.strictEqual(t.sheet.getRange2("E2").getFormula(), t.formula, "the cells are restored");
		assert.strictEqual(calcColSaved(t.sheet), null);
	});

	QUnit.test("Calculated column: a table cut to another sheet drops a definition that lost its sheet", function (assert) {
		let t = calcColSetup();
		let target = wb.createWorksheet(wb.getWorksheetCount(), "CalcColCut" + calcColSheetNo);
		let from = new Asc.Range(0, 0, 4, 3);
		// The editor's cut and paste; only its closing UI refresh is stubbed.
		let view = api.wb.getWorksheet(t.sheet.getIndex());
		let viewTo = api.wb.getWorksheet(target.getIndex());
		viewTo._updateSelectionNameAndInfo = function () {
		};
		viewTo.draw = function () {
		};
		view.applyCutRange(from, from, viewTo);
		assert.strictEqual(target.TableParts.length, 1, "table moved");
		assert.ok(target.getRange2("E2").getFormula().indexOf(t.sheet.getName() + "!$H$1") > 0, "the cells name the old sheet");
		assert.strictEqual(calcColSaved(target), null, "the unqualified definition is not saved");
	});

	QUnit.test("Calculated column: a definition pointing at the table it was copied from is not saved", function (assert) {
		// What a replayed paste leaves: the pasted cells are shifted, the
		// definition from history data still names the source rows.
		let t = calcColSetup(calcColNoFormula);
		calcColDefine(t.sheet, "B2*C2");
		calcColFill(t.sheet, "E", 2, 4, function (row) {
			return "K" + (row + 9) + "*L" + (row + 9);
		});
		assert.strictEqual(calcColSaved(t.sheet), null);
	});

	QUnit.test("Calculated column: relative references match row by row", function (assert) {
		let relative = function (row) {
			return "B" + row + "*C" + row;
		};
		let t = calcColSetup(calcColNoFormula);
		calcColDefine(t.sheet, relative(2));
		calcColFill(t.sheet, "E", 2, 4, relative);
		assert.strictEqual(calcColSaved(t.sheet), relative(2), "first data row");
		t.sheet.getRange2("E2").setValue("5");
		assert.strictEqual(calcColSaved(t.sheet), relative(2), "a later row still matches at its offset");
		calcColFill(t.sheet, "E", 2, 4, function () {
			return relative(2);
		});
		t.sheet.getRange2("E2").setValue("5");
		assert.strictEqual(calcColSaved(t.sheet), null, "the same text in a later row is a different formula");
	});

	QUnit.test("Calculated column: one matching cell keeps the definition", function (assert) {
		let t = calcColSetup();
		t.sheet.getRange2("E2").setValue("7");
		t.sheet.getRange2("E3").setValue("=B3+1");
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "overridden cells");
		t.sheet.getRange2("E4").setValue("8");
		assert.strictEqual(calcColSaved(t.sheet), null, "no cell left that bears it out");

		let s = calcColSetup();
		calcColOp(function () {
			s.sheet.getRange2("A3:E3").addCellsShiftBottom();
		});
		assert.strictEqual(calcColSaved(s.sheet), s.formula, "an added empty row");
	});

	QUnit.test("Calculated column: shared cell formulas match", function (assert) {
		let t = calcColSetup(calcColNoFormula);
		calcColDefine(t.sheet, "B2*C2");
		let base = new AscCommonExcel.CCellWithFormula(t.sheet, 1, 4);
		let parsed = new AscCommonExcel.parserFormula("B2*C2", base, t.sheet);
		assert.ok(parsed.parse(), "parsed");
		parsed.setShared(new Asc.Range(4, 1, 4, 3), base);
		[1, 2, 3].forEach(function (row) {
			t.sheet._getCell(row, 4, function (cell) {
				cell.setFormulaInternal(parsed);
			});
		});
		t.sheet.getRange2("E2").setValue("5");
		assert.strictEqual(t.sheet.getRange2("E3").getFormula(), "B3*C3", "shared formula in place");
		assert.strictEqual(calcColSaved(t.sheet), "B2*C2");
	});

	QUnit.test("Calculated column: a copy of the table is checked too", function (assert) {
		let t = calcColSetup();
		let copied = function () {
			api.wbModel.setActive(t.sheet.getIndex());
			let data = new AscCommonExcel.BinaryFileWriter(wb, new Asc.Range(0, 0, 4, 3)).Write();
			let readWb = new AscCommonExcel.Workbook(undefined, undefined, false);
			readWb.DrawingDocument = wb.DrawingDocument;
			AscFormat.ExecuteNoHistory(function () {
				new AscCommonExcel.BinaryFileReader(true).Read(data, readWb);
			});
			return calcColColumn(readWb.aWorksheets[0].TableParts[0], "Total").CalculatedColumnFormula;
		};
		assert.strictEqual(copied(), t.formula, "a definition the cells hold is copied");
		calcColFill(t.sheet, "E", 2, 4, function (row) {
			return "B" + row + "*1000";
		});
		assert.strictEqual(copied(), null, "a stale one is not");
	});

	QUnit.test("Calculated column: formulas hidden from the user don't count", function (assert) {
		let t = calcColSetup();
		let isProtected = t.sheet.isUserProtectedRangesIntersectionCell;
		t.sheet.isUserProtectedRangesIntersectionCell = function (cell) {
			return 4 === cell.nCol;
		};
		wb.checkProtectedValue = true;
		try {
			assert.strictEqual(calcColSaved(t.sheet), null);
		} finally {
			wb.checkProtectedValue = false;
			t.sheet.isUserProtectedRangesIntersectionCell = isProtected;
		}
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "a normal save keeps it");
	});

	QUnit.test("Calculated column: array formula cells don't count", function (assert) {
		let t = calcColSetup(calcColNoFormula);
		calcColDefine(t.sheet, "B2*C2");
		[2, 3, 4].forEach(function (row) {
			t.sheet.getRange2("E" + row).setValue("=B" + row + "*C" + row, undefined, undefined, new Asc.Range(4, row - 1, 4, row - 1));
		});
		assert.strictEqual(calcColSaved(t.sheet), null);
	});

	QUnit.test("Calculated column: column rename and undo", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price") + "+$H$1", "rename followed");
		calcColUndo();
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "undo restores");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "C1", "Cost");
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Qty") + "*" + calcColThisRow(t.tableName, "Cost") + "+$H$1", "still follows edits after undo");
	});

	QUnit.test("Calculated column: column insert", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			t.sheet.getRange2("B1:B4").addCellsShiftRight();
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Qty") + "*" + calcColThisRow(t.tableName, "Price") + "+$I$1", "insert inside the table");
		calcColUndo();
		assert.strictEqual(calcColSaved(t.sheet), null, "undo leaves $H$1 shifted in the definition, so it is left out");

		let s = calcColSetup();
		calcColOp(function () {
			s.sheet.insertColsBefore(1, 1);
		});
		assert.strictEqual(calcColSaved(s.sheet), calcColThisRow(s.tableName, "Qty") + "*" + calcColThisRow(s.tableName, "Price") + "+$I$1", "whole sheet column insert");
	});

	QUnit.test("Calculated column: delete an unreferenced column", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			t.sheet.getRange2("D1:D4").deleteCellsShiftLeft();
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Qty") + "*" + calcColThisRow(t.tableName, "Price") + "+$G$1", "delete inside the table");
		calcColUndo();
		assert.strictEqual(calcColSaved(t.sheet), null, "undo leaves $H$1 shifted in the definition, so it is left out");

		let s = calcColSetup();
		calcColOp(function () {
			s.sheet.removeCols(3, 3);
		});
		assert.strictEqual(calcColSaved(s.sheet), calcColThisRow(s.tableName, "Qty") + "*" + calcColThisRow(s.tableName, "Price") + "+$G$1", "whole sheet column delete");
	});

	QUnit.test("Calculated column: delete a referenced column", function (assert) {
		[function (sheet) {
			sheet.getRange2("C1:C4").deleteCellsShiftLeft();
		}, function (sheet) {
			sheet.removeCols(2, 2);
		}].forEach(function (del, i) {
			let desc = i ? "sheet column: " : "table column: ";
			let t = calcColSetup(calcColStructured);
			calcColOp(function () {
				del(t.sheet);
			});
			let total = calcColColumn(t.sheet.TableParts[0], "Total");
			assert.strictEqual(total.CalculatedColumnFormula, null, desc + "nothing to save while it holds #REF!");
			assert.strictEqual(calcColSaved(t.sheet), null, desc + "nothing written");
			assert.ok(calcColHooks.getParsed(total), desc + "parsed copy kept for undo");
			calcColUndo();
			assert.strictEqual(calcColSaved(t.sheet), t.formula, desc + "undo brings it back");
			calcColOp(function () {
				calcColRenameHeader(t.sheet, "B1", "Quantity");
			});
			assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price"), desc + "still follows edits after undo");
		});
	});

	QUnit.test("Calculated column: a removed column or table stops listening", function (assert) {
		let t = calcColSetup(calcColStructured);
		let total = calcColColumn(t.sheet.TableParts[0], "Total");
		calcColOp(function () {
			t.sheet.getRange2("E1:E4").deleteCellsShiftLeft();
		});
		assert.strictEqual(calcColColumn(t.sheet.TableParts[0], "Total"), null, "column deleted");
		assert.strictEqual(calcColHooks.getParsed(total).isInDependencies, false, "deleted column: parsed copy no longer listening");
		calcColUndo();
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "undo brings the column back with its formula");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price"), "and follows edits after undo");

		let s = calcColSetup();
		total = calcColColumn(s.sheet.TableParts[0], "Total");
		s.sheet.deleteTablePart(0);
		assert.strictEqual(calcColHooks.getParsed(total).isInDependencies, false, "deleted table: parsed copy no longer listening");
	});

	QUnit.test("Calculated column: sheet delete and undo", function (assert) {
		let t = calcColSetup();
		let name = t.sheet.getName();
		calcColOp(function () {
			wb.removeWorksheet(t.sheet.getIndex());
		});
		assert.strictEqual(wb.getWorksheetByName(name), null, "sheet deleted");
		calcColUndo();
		let sheet = wb.getWorksheetByName(name);
		assert.ok(sheet, "undo brings the sheet back");
		assert.strictEqual(calcColSaved(sheet), t.formula, "with its formula");
		calcColOp(function () {
			calcColRenameHeader(sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price") + "+$H$1", "still follows edits after undo");
	});

	QUnit.test("Calculated column: a formula that throws while parsing doesn't stop the open", function (assert) {
		let t = calcColSetup();
		let total = calcColColumn(t.sheet.TableParts[0], "Total");
		total[calcColHooks.parsedField] = null;
		let parse = AscCommonExcel.parserFormula.prototype.parse;
		let consoleError = console.error;
		let logged = [];
		AscCommonExcel.parserFormula.prototype.parse = function () {
			throw new Error("parse failed");
		};
		console.error = function (msg) {
			logged.push(msg);
		};
		try {
			calcColHooks.attachToWorkbook(wb, true);
		} finally {
			AscCommonExcel.parserFormula.prototype.parse = parse;
			console.error = consoleError;
		}
		assert.strictEqual(total.CalculatedColumnFormula, t.formula, "text kept");
		assert.strictEqual(calcColHooks.getParsed(total), null, "no parsed copy");
		assert.strictEqual(logged.length, 1, "logged once");
		calcColHooks.attachToWorkbook(wb, true);
	});

	QUnit.test("Calculated column: convert to range and undo", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			t.sheet.autoFilters.convertTableToRange(t.tableName);
		});
		assert.strictEqual(t.sheet.TableParts.length, 0, "table converted");
		calcColUndo();
		assert.strictEqual(t.sheet.TableParts.length, 1, "undo brings the table back");
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "with its formula");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price") + "+$H$1", "still follows edits after undo");
	});

	QUnit.test("Calculated column: sheet rename", function (assert) {
		let other = wb.createWorksheet(wb.getWorksheetCount(), "CalcColRef" + calcColSheetNo);
		let t = calcColSetup(function (tableName) {
			return calcColThisRow(tableName, "Qty") + "*" + other.getName() + "!$A$1";
		});
		calcColOp(function () {
			other.setName("CalcColRenamed" + calcColSheetNo);
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Qty") + "*" + other.getName() + "!$A$1", "names the renamed sheet");
	});

	QUnit.test("Calculated column: copy sheet", function (assert) {
		let t = calcColSetup();
		wb.copyWorksheet(t.sheet.getIndex(), wb.getWorksheetCount());
		let copy = wb.getWorksheet(wb.getWorksheetCount() - 1);
		let copyName = copy.TableParts[0].DisplayName;
		assert.notStrictEqual(copyName, t.tableName, "the copy has its own table");
		assert.strictEqual(calcColSaved(copy), calcColThisRow(copyName, "Qty") + "*" + calcColThisRow(copyName, "Price") + "+$H$1", "the copy names its own table");
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "the original is unchanged");
		calcColOp(function () {
			calcColRenameHeader(copy, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(copy), calcColThisRow(copyName, "Quantity") + "*" + calcColThisRow(copyName, "Price") + "+$H$1", "the copy follows its own edits");
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "the original doesn't follow the copy");
	});

	QUnit.test("Calculated column: typing in the totals cell leaves it alone", function (assert) {
		let t = calcColSetup();
		t.sheet.autoFilters.changeFormatTableInfo(t.tableName, Asc.c_oAscChangeTableStyleInfo.rowTotal, true);
		AscCommon.History.Clear();
		let totalsCell = t.sheet.getRange2("E5");
		calcColOp(function () {
			totalsCell.setValue("Sum");
			t.sheet.checkChangeTablesContent(totalsCell.bbox);
		});
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "kept after a label");
		calcColOp(function () {
			totalsCell.setValue("=SUBTOTAL(109," + t.tableName + "[Total])");
			t.sheet.checkChangeTablesContent(totalsCell.bbox);
		});
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "kept after a function");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price") + "+$H$1", "still follows edits");
	});

	QUnit.test("Calculated column: text that doesn't parse is saved unchanged", function (assert) {
		let t = calcColSetup(calcColNoFormula);
		calcColDefine(t.sheet, "[@Qty]*[@Price]");
		// As a file load leaves it: the text on the cell, whether or not it parses.
		t.sheet._getCell(1, 4, function (cell) {
			cell.setFormulaInternal(new AscCommonExcel.parserFormula("[@Qty]*[@Price]", cell, t.sheet));
		});
		calcColHooks.attachToWorkbook(wb, true);
		assert.strictEqual(calcColSaved(t.sheet), "[@Qty]*[@Price]", "read and written back");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "D1", "Remark");
		});
		calcColOp(function () {
			t.sheet.getRange2("D1:D4").deleteCellsShiftLeft();
		});
		assert.strictEqual(calcColSaved(t.sheet), "[@Qty]*[@Price]", "unchanged after structural edits");
		wb.copyWorksheet(t.sheet.getIndex(), wb.getWorksheetCount());
		assert.strictEqual(calcColSaved(wb.getWorksheet(wb.getWorksheetCount() - 1)), "[@Qty]*[@Price]", "unchanged in a copied sheet");
	});

	QUnit.test("Calculated column: table rebuilt from history data", function (assert) {
		let t = calcColSetup();
		let history = new AscCommonExcel.UndoRedoData_AutoFilter();
		history.tablePart = t.sheet.TableParts[0];
		let binary = history.getProperty(history.Properties.tablePart, t.sheet.getId());
		let readHistory = new AscCommonExcel.UndoRedoData_AutoFilter();
		readHistory.setProperty(readHistory.Properties.tablePart, binary);
		assert.strictEqual(calcColColumn(readHistory.tablePart, "Total").CalculatedColumnFormula, t.formula, "formula read from history data");

		let s = calcColSetup();
		let added = s.sheet.autoFilters._addNewFilter(new Asc.Range(0, 9, 4, 12), "TableStyleMedium2", false,
			null, readHistory.tablePart, {offsetCol: 0, offsetRow: 9});
		let addedName = added.DisplayName;
		let addedTotal = calcColColumn(added, "Total");
		assert.ok(calcColHooks.getParsed(addedTotal), "the added table gets a parsed copy");
		assert.strictEqual(addedTotal.CalculatedColumnFormula, calcColThisRow(addedName, "Qty") + "*" + calcColThisRow(addedName, "Price") + "+$H$1", "names the added table");
	});

	QUnit.test("Calculated column: recalculate all and sheet delete", function (assert) {
		let t = calcColSetup();
		let other = calcColSetup(function (tableName) {
			return calcColThisRow(tableName, "Qty") + "*" + t.sheet.getName() + "!$A$1";
		});
		wb.calculate(Asc.c_oAscCalculateType.All);
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "kept after recalculate all");
		assert.ok(calcColHooks.getParsed(calcColColumn(t.sheet.TableParts[0], "Total")).isInDependencies, "still listening after recalculate all");
		wb.removeWorksheet(t.sheet.getIndex());
		assert.strictEqual(wb.getWorksheetByName(t.sheet.getName()), null, "sheet deleted");
		assert.strictEqual(calcColSaved(other.sheet), null, "a formula left pointing at the deleted sheet is not saved");
	});

	QUnit.test("Calculated column: rename a column, then copy the sheet", function (assert) {
		let t = calcColSetup();
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		wb.copyWorksheet(t.sheet.getIndex(), wb.getWorksheetCount());
		let copy = wb.getWorksheet(wb.getWorksheetCount() - 1);
		let copyName = copy.TableParts[0].DisplayName;
		assert.strictEqual(calcColSaved(copy), calcColThisRow(copyName, "Quantity") + "*" + calcColThisRow(copyName, "Price") + "+$H$1", "the copy has the renamed column");
	});

	// R1C1 is a user setting that stays on while editing; the file holds A1 text.
	// Not inserting columns here: in R1C1 mode a shift leaves R1C1 references in
	// cell formulas too, an engine issue outside this formula.
	QUnit.test("Calculated column: rename and copy sheet in R1C1 mode save A1 text", function (assert) {
		let renameHeader = function (sheet, col, val) {
			sheet.getRange4(0, col).setValue(val);
			sheet.checkChangeTablesContent(sheet.getRange4(0, col).bbox);
		};
		let t = calcColSetup();
		let copy;
		let r1c1Mode = AscCommonExcel.g_R1C1Mode;
		AscCommonExcel.g_R1C1Mode = true;
		try {
			calcColOp(function () {
				renameHeader(t.sheet, 1, "Quantity");
			});
			wb.copyWorksheet(t.sheet.getIndex(), wb.getWorksheetCount());
			copy = wb.getWorksheet(wb.getWorksheetCount() - 1);
			calcColOp(function () {
				renameHeader(copy, 2, "Cost");
			});
		} finally {
			AscCommonExcel.g_R1C1Mode = r1c1Mode;
		}
		let copyName = copy.TableParts[0].DisplayName;
		assert.strictEqual(calcColSaved(t.sheet), calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price") + "+$H$1", "rename");
		assert.strictEqual(calcColSaved(copy), calcColThisRow(copyName, "Quantity") + "*" + calcColThisRow(copyName, "Cost") + "+$H$1", "the copy names its own table and follows its edits");
	});

	// Co-authors and the server save get a pasted table as history data, after
	// the table it came from may have gone (another workbook, or deleted).
	QUnit.test("Calculated column: table rebuilt from history data after its source is gone", function (assert) {
		let t = calcColSetup();
		let history = new AscCommonExcel.UndoRedoData_AutoFilter();
		history.tablePart = t.sheet.TableParts[0];
		let binary = history.getProperty(history.Properties.tablePart, t.sheet.getId());
		let readHistory = new AscCommonExcel.UndoRedoData_AutoFilter();
		readHistory.setProperty(readHistory.Properties.tablePart, binary);
		t.sheet.deleteTablePart(0);

		let s = calcColSetup();
		let added = s.sheet.autoFilters._addNewFilter(new Asc.Range(0, 9, 4, 12), "TableStyleMedium2", false,
			null, readHistory.tablePart, {offsetCol: 0, offsetRow: 9});
		let addedName = added.DisplayName;
		assert.strictEqual(calcColColumn(added, "Total").CalculatedColumnFormula, calcColThisRow(addedName, "Qty") + "*" + calcColThisRow(addedName, "Price") + "+$H$1", "names the added table");
		calcColOp(function () {
			calcColRenameHeader(s.sheet, "B10", "Quantity");
		});
		assert.strictEqual(calcColColumn(added, "Total").CalculatedColumnFormula, calcColThisRow(addedName, "Quantity") + "*" + calcColThisRow(addedName, "Price") + "+$H$1", "and follows its edits");
	});

	QUnit.test("Calculated column: a formula that throws while parsing doesn't stop a sheet copy", function (assert) {
		let t = calcColSetup();
		let count = wb.getWorksheetCount();
		let parse = AscCommonExcel.parserFormula.prototype.parse;
		let consoleError = console.error;
		let logged = [];
		AscCommonExcel.parserFormula.prototype.parse = function () {
			if (this.parent && this.parent.column) {
				throw new Error("parse failed");
			}
			return parse.apply(this, arguments);
		};
		console.error = function (msg) {
			logged.push(msg);
		};
		try {
			wb.copyWorksheet(t.sheet.getIndex(), count);
		} finally {
			AscCommonExcel.parserFormula.prototype.parse = parse;
			console.error = consoleError;
		}
		assert.strictEqual(wb.getWorksheetCount(), count + 1, "sheet copied");
		let copy = wb.getWorksheet(count);
		assert.strictEqual(copy.TableParts.length, 1, "with its table");
		assert.strictEqual(calcColColumn(copy.TableParts[0], "Total").CalculatedColumnFormula, t.formula, "text kept as it was");
		assert.ok(logged.length > 0, "logged");
		wb.removeWorksheet(count);
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "the original is unchanged");
	});

	QUnit.test("Calculated column: refreshing custom functions reaches the formula", function (assert) {
		let t = calcColSetup(function (tableName) {
			return "EOCALCCOLFN(" + calcColThisRow(tableName, "Qty") + ")";
		});
		let parsed = calcColHooks.getParsed(calcColColumn(t.sheet.TableParts[0], "Total"));
		assert.ok(parsed.unknownOrCustomFunction, "unknown function noted");
		let outStack = parsed.outStack;
		wb.addCustomFunctionToChanged();
		assert.notStrictEqual(parsed.outStack, outStack, "parsed again with the other formulas");
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		assert.strictEqual(calcColSaved(t.sheet), "EOCALCCOLFN(" + calcColThisRow(t.tableName, "Quantity") + ")", "still follows edits");
	});

	// The server save applies the recorded changes to the file again (redo path).
	QUnit.test("Calculated column: changes applied again, as the server save does", function (assert) {
		let t = calcColSetup(function (tableName) {
			return calcColThisRow(tableName, "Qty") + "*" + calcColThisRow(tableName, "Price");
		});
		t.sheet.getRange2("J10").setValue("=SUM(" + t.tableName + "[Qty])");
		AscCommon.History.Clear();
		calcColOp(function () {
			calcColRenameHeader(t.sheet, "B1", "Quantity");
		});
		let expected = calcColThisRow(t.tableName, "Quantity") + "*" + calcColThisRow(t.tableName, "Price");
		assert.strictEqual(calcColSaved(t.sheet), expected, "after the edits");

		let changes = api.wbModel.SerializeHistory()[0];
		calcColUndo();
		assert.strictEqual(calcColSaved(t.sheet), t.formula, "undone");
		let recalculateDrawingObjects = api.wb.recalculateDrawingObjects;
		api.wb.recalculateDrawingObjects = function () {
		};
		try {
			api.wbModel.DeserializeHistory(changes);
		} finally {
			api.wb.recalculateDrawingObjects = recalculateDrawingObjects;
		}
		assert.strictEqual(t.sheet.getRange2("B1").getValue(), "Quantity", "changes applied");
		assert.strictEqual(t.sheet.getRange2("J10").getFormula(), "SUM(" + t.tableName + "[Quantity])", "a cell formula follows the applied changes");
		assert.strictEqual(calcColSaved(t.sheet), expected, "the formula follows the applied changes");
	});
});
