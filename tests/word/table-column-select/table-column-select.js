/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	window["NATIVE_EDITOR_ENJINE_SYNC_RECALC"] = true;
	let logicDocument = AscTest.CreateLogicDocument();
	let drawingDocument = logicDocument.DrawingDocument;
	["UpdateTableRuler", "LockCursorTypeCur", "UnlockCursorType", "LockCursorType", "EndTrackTable", "StartTrackTable", "IsMobileVersion"].forEach(function(name)
	{
		if (!drawingDocument[name])
			drawingDocument[name] = function(){ return false; };
	});

	const px = function(n){return drawingDocument.GetMMPerDot(n);};

	// Header with text (optional), then a table as the first element of the main text
	function setup(withHeader)
	{
		AscTest.ClearDocument();
		let sectPr = logicDocument.GetFinalSectPr();
		if (withHeader)
		{
			let headerContent = AscTest.CreateDefaultHeader(sectPr);
			AscTest.AddTextToParagraph(headerContent.GetElement(0), "Header");
		}
		else
		{
			sectPr.Set_Header_Default(null);
		}

		let table = AscTest.CreateTable(2, 2);
		AscTest.AddTextToParagraph(table.GetRow(0).GetCell(0).GetContent().GetElement(0), "A");
		logicDocument.PushToContent(table);
		let p = AscTest.CreateParagraph();
		AscTest.AddTextToParagraph(p, "After");
		logicDocument.PushToContent(p);
		AscTest.Recalculate();
		return table;
	}

	function hit(table, dy)
	{
		let page = table.Pages[0];
		let x    = page.X + 20;
		let y    = table.RowsInfo[0].Y[0] - dy;
		return table.private_CheckHitInBorder(x, y, 0).ColumnSelection;
	}

	QUnit.module("Column selection zone above a table");

	QUnit.test("Only a thin strip above the first row selects a column", function (assert)
	{
		let table = setup(false);
		assert.ok(logicDocument.GetPageContentFrame(0).Y < table.RowsInfo[0].Y[0] + 0.01, "the table starts at the top of the text");
		assert.true(hit(table, 0), "on the top border");
		assert.true(hit(table, px(2)), "2 px above when no header is in the way");
		assert.false(hit(table, px(12)), "12 px above: no column selection");
		assert.false(hit(table, 10), "10 mm above: no column selection");
	});

	QUnit.test("Above a table right under the header, the header area does not select a column", function (assert)
	{
		let table = setup(true);
		let frameY = logicDocument.GetPageContentFrame(0).Y;
		assert.true(hit(table, 0), "on the top border");
		assert.false(hit(table, px(5)), "5 px above, on the header text: no column selection");
		assert.false(hit(table, frameY - 5), "near the top of the page: no column selection");
	});

	function hitAt(table, x, dy)
	{
		return table.private_CheckHitInBorder(x, table.RowsInfo[0].Y[0] - dy, 0);
	}

	QUnit.test("Above the strip nothing of the table is hit, also at the left edge of a cell", function (assert)
	{
		[false, true].forEach(function(withHeader)
		{
			let table   = setup(withHeader);
			let page    = table.Pages[0];
			let info    = table.GetRow(0).GetCellInfo(0);
			let cellX   = page.X + info.X_grid_start;
			let name    = withHeader ? "with header: " : "without header: ";
			// just inside the left margin of the first cell, where a click selects the cell
			let r = hitAt(table, cellX + px(4), 10);
			assert.false(r.CellSelection, name + "10 mm above, at the left margin of a cell: no cell selection");
			assert.false(r.ColumnSelection, name + "10 mm above: no column selection");
			r = hitAt(table, cellX - px(4), 10);
			assert.false(r.RowSelection, name + "10 mm above, left of the table: no row selection");
			// the strip itself still works
			assert.true(hitAt(table, cellX + px(4), px(2)).ColumnSelection, name + "2 px above: column selection");
			// inside the table the cell selection zone is unchanged
			let inside = table.private_CheckHitInBorder(cellX + px(4), table.RowsInfo[0].Y[0] + table.RowsInfo[0].H[0] / 2, 0);
			assert.true(inside.CellSelection, name + "inside the cell at its left margin: cell selection");
		});
	});

	QUnit.test("A click in the header area does not select table cells", function (assert)
	{
		let table = setup(true);
		logicDocument.MoveCursorToEndPos();
		let e = {ClickCount : 1, Type : AscCommon.g_mouse_event_type_down, CtrlKey : false, ShiftKey : false, Button : 0};
		logicDocument.CurPage = 0;
		let y = table.RowsInfo[0].Y[0] - px(5);
		logicDocument.Selection_SetStart(table.Pages[0].X + 20, y, e);
		e.Type = AscCommon.g_mouse_event_type_up;
		logicDocument.Selection_SetEnd(table.Pages[0].X + 20, y, e);
		assert.false(table.IsCellSelection(), "no cells selected");
	});
});
