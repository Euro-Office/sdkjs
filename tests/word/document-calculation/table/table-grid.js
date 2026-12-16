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

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const eps = 0.01;

	function setupDocument()
	{
		AscTest.ClearDocument();
		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(400, 400);
		sectPr.SetPageMargins(50, 50, 50, 50);
	}
	
	function createTableNoCellW(rows, cols, tableGrid)
	{
		let table = AscTest.CreateTable(rows, cols);
		table.TableGrid = tableGrid;
		return table;
	}

	QUnit.module("Fixed layout", {
		beforeEach : function()
		{
			setupDocument();
		}
	});

	QUnit.test("RTL table reflects the cell grid and keeps logical navigation", function (assert)
	{
		const table = createTableNoCellW(1, 3, [20, 35, 50]);
		table.SetTableLayout(tbllayout_Fixed);
		const pr = table.Pr.Copy();
		pr.BidiVisual = true;
		table.SetPr(pr);
		logicDocument.PushToContent(table);
		AscTest.Recalculate();

		assert.deepEqual(table.TableGridCalc, [20, 35, 50], "Grid stays in file order");
		const row = table.GetRow(0);
		const first = row.GetCellInfo(0);
		const middle = row.GetCellInfo(1);
		const last = row.GetCellInfo(2);
		assert.close(first.X_grid_start, 85, eps, "First cell is at the right");
		assert.close(middle.X_grid_start, 50, eps, "Unequal widths stay with their cells");
		assert.close(last.X_grid_start, 0, eps, "Last cell is at the left");
		const page = table.Pages[0];
		const y = table.RowsInfo[0].Y[0] + table.RowsInfo[0].H[0] / 2;
		table.MoveCursorToXY(page.X + (first.X_grid_start + first.X_grid_end) / 2, y, false, false, 0);
		assert.strictEqual(table.CurCell, row.GetCell(0), "Click at the right selects the first cell");
		table.MoveCursorToCell(true);
		assert.strictEqual(table.CurCell, row.GetCell(1), "Tab moves to the next cell on the left");

		table.private_UpdateTableMarkup(0, 1, 0);
		assert.deepEqual(table.Markup.Cols, [50, 35, 20], "The ruler shows physical column order");
		const boundary = page.X + last.X_grid_end;
		const markup = table.Markup.CreateDublicate();
		markup.Cols[0] += 5;
		table.Update_TableMarkupFromRuler(markup, true, 1);
		AscTest.Recalculate();
		assert.close(table.TableGridCalc[1], 30, eps, "Dragging the first ruler handle resizes the column on its right");
		assert.close(table.Pages[0].X + row.GetCellInfo(2).X_grid_end, boundary + 5, eps, "The boundary follows the handle");
	});

	QUnit.test("DOCY table properties preserve an explicit LTR override", function (assert)
	{
		const style = new CStyle("RTL table", null, null, styletype_Table);
		style.TablePr.BidiVisual = true;
		logicDocument.GetStyles().Add(style);
		for (const direction of [undefined, false, true])
		{
			const original = new CTablePr();
			original.BidiVisual = direction;
			const memory = new AscCommon.CMemory();
			const writer = new Binary_tblPrWriter(memory, {}, new AscCommonWord.DocSaveParams());
			writer.WriteTblPr(original);
			const length = memory.GetCurPosition();
			const reader = new Binary_tblPrReader(logicDocument, {}, new AscCommon.FT_Stream2(memory.GetData(), length));
			const reopened = new CTablePr();
			reader.bcr.Read1(length, (type, size) => reader.Read_tblPr(type, size, reopened));
			assert.strictEqual(reopened.BidiVisual, direction, "The table properties retain the direct value");

			const table = AscTest.CreateTable(1, 2, [20, 35]);
			logicDocument.PushToContent(table);
			table.Set_TableStyle(style.GetId(), true);
			table.SetPr(reopened);
			assert.strictEqual(table.IsBidiVisual(), direction !== false, "Only an explicit LTR value overrides the RTL style");
		}
	});

	QUnit.test("Test: cell widths smaller than grid shrink columns", function (assert)
	{
		let table = createTableNoCellW(2, 3, [50, 50, 50]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		table.GetRow(0).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 30));
		table.GetRow(0).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 25));
		table.GetRow(0).GetCell(2).SetW(new CTableMeasurement(tblwidth_Mm, 40));

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 30, eps, "Column 0 should shrink from 50 to 30");
		assert.close(table.TableGridCalc[1], 25, eps, "Column 1 should shrink from 50 to 25");
		assert.close(table.TableGridCalc[2], 40, eps, "Column 2 should shrink from 50 to 40");
		
		AscTest.ClearDocument();
		table = AscTest.CreateTable(2, 3, [50, 50, 50]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);
		
		table.GetRow(0).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 30));
		table.GetRow(0).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 25));
		table.GetRow(0).GetCell(2).SetW(new CTableMeasurement(tblwidth_Mm, 40));
		
		AscTest.Recalculate();
		
		assert.close(table.TableGridCalc[0], 50, eps, "Column 0 should shrink from 50 to 30");
		assert.close(table.TableGridCalc[1], 50, eps, "Column 1 should shrink from 50 to 25");
		assert.close(table.TableGridCalc[2], 50, eps, "Column 2 should shrink from 50 to 40");
	});

	QUnit.test("Test: cell widths larger than grid expand columns", function (assert)
	{
		let table = createTableNoCellW(1, 3, [30, 30, 30]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		table.GetRow(0).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 50));
		table.GetRow(0).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 60));
		table.GetRow(0).GetCell(2).SetW(new CTableMeasurement(tblwidth_Mm, 70));

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 50, eps, "Column 0 should expand from 30 to 50");
		assert.close(table.TableGridCalc[1], 60, eps, "Column 1 should expand from 30 to 60");
		assert.close(table.TableGridCalc[2], 70, eps, "Column 2 should expand from 30 to 70");
	});

	QUnit.test("Test: maximum cell width wins across multiple rows", function (assert)
	{
		let table = createTableNoCellW(3, 2, [50, 50]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		table.GetRow(0).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 30));
		table.GetRow(1).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 45));
		table.GetRow(2).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 35));

		table.GetRow(0).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 60));
		table.GetRow(1).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 55));
		table.GetRow(2).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 58));

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 45, eps, "Column 0 should be max(30, 45, 35) = 45");
		assert.close(table.TableGridCalc[1], 60, eps, "Column 1 should be max(60, 55, 58) = 60");
	});

	QUnit.test("Test: auto width cells fall back to original grid", function (assert)
	{
		let table = createTableNoCellW(1, 3, [50, 60, 70]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 50, eps, "Column 0 should keep original grid value 50");
		assert.close(table.TableGridCalc[1], 60, eps, "Column 1 should keep original grid value 60");
		assert.close(table.TableGridCalc[2], 70, eps, "Column 2 should keep original grid value 70");
	});

	QUnit.test("Test: mixed explicit and auto widths", function (assert)
	{
		let table = createTableNoCellW(2, 3, [50, 60, 70]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		table.GetRow(0).GetCell(1).SetW(new CTableMeasurement(tblwidth_Mm, 40));

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 50, eps, "Column 0 (no explicit width) should keep original grid 50");
		assert.close(table.TableGridCalc[1], 40, eps, "Column 1 should use cell width 40");
		assert.close(table.TableGridCalc[2], 70, eps, "Column 2 (no explicit width) should keep original grid 70");
	});

	QUnit.test("Test: vmerge_Continue cells are ignored", function (assert)
	{
		let table = createTableNoCellW(2, 2, [50, 50]);
		table.SetTableLayout(tbllayout_Fixed);
		logicDocument.PushToContent(table);

		table.GetRow(0).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 30));
		table.GetRow(1).GetCell(0).SetVMerge(vmerge_Continue);
		table.GetRow(1).GetCell(0).SetW(new CTableMeasurement(tblwidth_Mm, 80));

		AscTest.Recalculate();

		assert.close(table.TableGridCalc[0], 30, eps, "Column 0 should be 30 (vmerge_Continue cell with 80 is ignored)");
	});
});
