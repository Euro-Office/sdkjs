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

$(function ()
{
	// Temporary we use epsilon equal to 2 twips instead of 1
	const epsilon = AscCommon.TwipsToMM(2);
	
	const logicDocument = AscTest.CreateLogicDocument();


	QUnit.module("Test the positioning of flow tables");

	QUnit.test("Flow table inside another table", function (assert)
	{
		// Здесь мы проверяем горизонтальную позицию вложенной таблицы

		logicDocument.Settings.CompatibilityMode = AscCommon.document_compatibility_mode_Word15;
		AscTest.ClearDocument();

		let p1 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p1);

		let table = AscTest.CreateTable(1, 1);
		logicDocument.PushToContent(table);
		AscTest.RemoveTableBorders(table);

		let cell = table.GetRow(0).GetCell(0);
		cell.Set_Margins({
			Left   : {W : 10, Type : tblwidth_Mm},
			Top    : {W : 0, Type : tblwidth_Mm},
			Right  : {W : 10, Type : tblwidth_Mm},
			Bottom : {W : 0, Type : tblwidth_Mm}
		}, -1);

		let p2 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p2);

		let sectPr = logicDocument.GetFinalSectPr();
		sectPr.SetPageMargins(20, 20, 20, 20);

		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 1, "Check pages count of the document");
		assert.strictEqual(table.GetPageBounds(0).Left, 20, "Check left position of outer table");

		let innerTable  = AscTest.CreateTable(1, 1);
		let cellContent = cell.GetContent();
		cellContent.PushToContent(innerTable);

		AscTest.RemoveTableBorders(innerTable);

		AscTest.Recalculate();
		assert.strictEqual(innerTable.GetPageBounds(0).Left, 30, "Check left position of the inner inline table");

		innerTable.SetInline(false);
		innerTable.SetPositionH(Asc.c_oAscHAnchor.Page, false, 0);
		innerTable.SetPositionV(Asc.c_oAscVAnchor.Page, false, 0);

		AscTest.Recalculate();
		assert.strictEqual(innerTable.GetPageBounds(0).Left, 20, "Check left position of the inner flow table (Page position 0)");

		// https://bugzilla.onlyoffice.com/show_bug.cgi?id=46314
		innerTable.SetPositionH(Asc.c_oAscHAnchor.Margin, false, 0);
		AscTest.Recalculate();
		assert.strictEqual(innerTable.GetPageBounds(0).Left, 30, "Check left position of the inner inline table (Margin position 0)");

		innerTable.SetPositionH(Asc.c_oAscHAnchor.Margin, true, Asc.c_oAscXAlign.Left);
		AscTest.Recalculate();
		assert.strictEqual(innerTable.GetPageBounds(0).Left, 30, "Check left position of the inner inline table (Margin align left)");

	});

	QUnit.test("Check table position in second section on page", function (assert)
	{
		// https://bugzilla.onlyoffice.com/show_bug.cgi?id=42163

		logicDocument.Settings.CompatibilityMode = AscCommon.document_compatibility_mode_Word15;
		AscTest.ClearDocument();

		let p1 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p1);

		let table = AscTest.CreateTable(1, 1);
		logicDocument.PushToContent(table);
		AscTest.RemoveTableBorders(table);

		let p2 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p2);

		let sectPr = logicDocument.GetFinalSectPr();
		sectPr.SetType(Asc.c_oAscSectionBreakType.Continuous);
		sectPr.SetPageMargins(20, 20, 20, 20);

		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 1, "Check pages count of the document");
		assert.strictEqual(table.GetPageBounds(0).Left, 20, "Check the left position of the inline table");

		sectPr = new AscWord.SectPr();
		sectPr.SetPageMargins(40, 40, 40, 40);
		sectPr.SetType(Asc.c_oAscSectionBreakType.Continuous);
		p1.SetSectionPr(sectPr);

		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 1, "Check pages count of the document");
		assert.strictEqual(table.GetPageBounds(0).Left, 20, "Add section to the page and check the left position of the inline table");

		p1.RemoveSectionPr();

		table.SetInline(false);
		table.SetPositionH(Asc.c_oAscHAnchor.Margin, true, Asc.c_oAscXAlign.Left);
		table.SetPositionV(Asc.c_oAscVAnchor.Page, false, 100);

		AscTest.Recalculate();
		assert.ok(!table.IsInline(), "Make table float");
		assert.strictEqual(table.GetPageBounds(0).Left, 20, "Check the left position of the float table");

		p1.SetSectionPr(sectPr);

		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 1, "Check pages count of the document");
		assert.strictEqual(table.GetPageBounds(0).Left, 20, "Add section to the page and check the left position of the float table");
	});
	
	QUnit.test("Check table overlap", function (assert)
	{
		AscTest.ClearDocument();

		let sectPr = logicDocument.GetFinalSectPr();
		sectPr.SetPageMargins(20, 20, 20, 20);
		
		const rowHeight = 30;
		function createTable(rows, cols)
		{
			let t = AscTest.CreateTable(rows, cols);
			for (let iRow = 0; iRow < t.GetRowsCount(); ++iRow)
			{
				t.GetRow(iRow).SetHeight(rowHeight, Asc.linerule_AtLeast);
			}
			
			t.SetInline(false);
			t.SetPositionH(Asc.c_oAscHAnchor.Page, false, 0);
			t.SetPositionV(Asc.c_oAscVAnchor.Page, false, 0);
			AscTest.RemoveTableBorders(t);
			return t;
		}
		
		let table1 = createTable(2, 2);
		logicDocument.AddToContent(0, table1);
		
		let table2 = createTable(2, 2);
		logicDocument.AddToContent(1, table2);
		
		table1.setAllowOverlap(true);
		table2.setAllowOverlap(true);
		
		table1.SetPositionV(Asc.c_oAscVAnchor.Page, false, 0);
		table2.SetPositionV(Asc.c_oAscVAnchor.Page, false, 10);

		AscTest.Recalculate();
		assert.close(table1.GetPageBounds(0).Top, 0, epsilon, "Check top position of the first table");
		assert.close(table2.GetPageBounds(0).Top, 10, epsilon, "Check top position of the second table");
		
		table1.setAllowOverlap(false);
		table2.setAllowOverlap(true);
		
		AscTest.Recalculate();
		assert.close(table1.GetPageBounds(0).Top, 0, epsilon, "Check top position of the first table");
		assert.close(table2.GetPageBounds(0).Top, 2 * rowHeight, epsilon, "Check top position of the second table");
		
		table1.SetPositionH(Asc.c_oAscHAnchor.Page, false, 50);
		table2.SetPositionH(Asc.c_oAscHAnchor.Page, false, 50);

		table1.setAllowOverlap(true);
		table2.setAllowOverlap(true);
		
		table1.SetPositionV(Asc.c_oAscVAnchor.Text, false, 0);
		table2.SetPositionV(Asc.c_oAscVAnchor.Text, false, 10);
		
		AscTest.Recalculate();
		assert.close(table1.GetPageBounds(0).Top, 20, epsilon, "Check top position of the first table");
		assert.close(table2.GetPageBounds(0).Top, 30, epsilon, "Check top position of the second table");
		
		table1.setAllowOverlap(false);
		table2.setAllowOverlap(false);
		
		AscTest.Recalculate();
		assert.close(table1.GetPageBounds(0).Top, 20, epsilon, "Check top position of the first table");
		assert.close(table2.GetPageBounds(0).Top, 20 + 2 * rowHeight, epsilon, "Check top position of the second table");
	});
	
	
	QUnit.test("Check flow table positioning in a header/footer (bug 67673)", function (assert)
	{
		AscTest.ClearDocument();
		let p1 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p1);
		
		let sectPr = logicDocument.GetFinalSectPr();
		sectPr.SetPageMargins(50, 50, 50, 50);
		sectPr.SetPageSize(100, 200);
		sectPr.SetPageMarginHeader(20);
		
		let t = AscTest.CreateTable(1, 1);
		t.GetRow(0).SetHeight(150, Asc.linerule_AtLeast);
		t.SetInline(false);
		t.SetPositionH(Asc.c_oAscHAnchor.Page, false, 0);
		t.SetPositionV(Asc.c_oAscVAnchor.Page, false, 20);
		AscTest.RemoveTableBorders(t);
		
		let header = AscTest.CreateDefaultHeader(sectPr);
		header.AddToContent(1, t);
		
		p1 = header.GetElement(0);
		p1.SetParagraphSpacing({Before : 0, After : 0, Line : 1, LineRule : Asc.linerule_Auto});
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		AscTest.Recalculate();
		assert.strictEqual(t.GetPagesCount(), 1, "Check page count");
		assert.strictEqual(t.IsEmptyPage(0), false, "Check page content");
		assert.close(t.GetPageBounds(0).Top, 20, epsilon, "Check top position of the table");
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word14);
		AscTest.Recalculate();
		assert.strictEqual(t.GetPagesCount(), 1, "Check top position of the first table");
		assert.strictEqual(t.IsEmptyPage(0), false, "Check page content");
		assert.close(t.GetPageBounds(0).Top, 20, epsilon, "Check top position of the table");
		
		t.SetPositionV(Asc.c_oAscVAnchor.Text, false, 0);

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word14);
		AscTest.Recalculate();
		assert.strictEqual(t.GetPagesCount(), 2, "Check page count");
		assert.strictEqual(t.IsEmptyPage(0), true, "Check page content");
		assert.strictEqual(t.IsEmptyPage(1), false, "Check page content");
		assert.close(t.GetPageBounds(0).Top, 20 + AscTest.FontHeight, epsilon, "Check top position of the table");
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		AscTest.Recalculate();
		assert.strictEqual(t.GetPagesCount(), 1, "Check page count");
		assert.strictEqual(t.IsEmptyPage(0), false, "Check page content");
		assert.close(t.GetPageBounds(0).Top, 20 + AscTest.FontHeight, epsilon, "Check top position of the table");
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.module("Inline table after a flow table");

	function createTableForOverlap(rows, cols, inline)
	{
		let t = AscTest.CreateTable(rows, cols, [10, 10]);
		for (let iRow = 0; iRow < t.GetRowsCount(); ++iRow)
		{
			t.GetRow(iRow).SetHeight(10, Asc.linerule_AtLeast);
		}

		AscTest.RemoveTableBorders(t);
		if (!inline)
		{
			// As Word writes a table that is placed right after a floating table: tblpY="19"
			t.SetInline(false);
			t.SetPositionH(Asc.c_oAscHAnchor.Margin, false, 0);
			t.SetPositionV(Asc.c_oAscVAnchor.Text, false, AscCommon.TwipsToMM(19));
		}
		return t;
	}

	function prepareDocument()
	{
		AscTest.ClearDocument();
		logicDocument.GetFinalSectPr().SetPageMargins(20, 20, 20, 20);
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
	}

	QUnit.test("Inline table directly after a flow table", function (assert)
	{
		prepareDocument();

		let flowTable   = createTableForOverlap(2, 2, false);
		let inlineTable = createTableForOverlap(2, 2, true);
		logicDocument.AddToContent(0, flowTable);
		logicDocument.AddToContent(1, inlineTable);
		AscTest.Recalculate();

		let flowBounds = flowTable.GetPageBounds(0);
		assert.close(flowBounds.Top, 20 + AscCommon.TwipsToMM(19), epsilon, "The flow table stays at its position");
		assert.close(inlineTable.GetPageBounds(0).Top, flowBounds.Bottom, epsilon,
			"The inline table starts below the flow table");

		flowTable.SetPositionH(Asc.c_oAscHAnchor.Margin, false, 30);
		AscTest.Recalculate();
		assert.close(inlineTable.GetPageBounds(0).Top, 20, epsilon, "A flow table beside the table does not move it");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.test("Inline table after two flow tables that must not overlap", function (assert)
	{
		prepareDocument();

		let flowTable1  = createTableForOverlap(2, 2, false);
		let flowTable2  = createTableForOverlap(2, 2, false);
		let inlineTable = createTableForOverlap(2, 2, true);
		flowTable1.setAllowOverlap(false);
		flowTable2.setAllowOverlap(false);
		logicDocument.AddToContent(0, flowTable1);
		logicDocument.AddToContent(1, flowTable2);
		logicDocument.AddToContent(2, inlineTable);
		AscTest.Recalculate();

		let bottom1 = flowTable1.GetPageBounds(0).Bottom;
		let bottom2 = flowTable2.GetPageBounds(0).Bottom;
		assert.ok(flowTable2.GetPageBounds(0).Top >= bottom1 - epsilon, "The second flow table is below the first one");
		assert.close(inlineTable.GetPageBounds(0).Top, bottom2, epsilon,
			"The inline table starts below both flow tables");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.test("Inline table after a flow table in a block-level content control", function (assert)
	{
		prepareDocument();

		let cc = AscTest.CreateBlockLvlSdt();
		logicDocument.AddToContent(0, cc);

		let flowTable   = createTableForOverlap(2, 2, false);
		let inlineTable = createTableForOverlap(2, 2, true);
		cc.GetContent().AddToContent(0, flowTable);
		cc.GetContent().AddToContent(1, inlineTable);
		AscTest.Recalculate();

		let flowBottom = flowTable.GetPageBounds(0).Bottom;
		assert.close(inlineTable.GetPageBounds(0).Top, flowBottom, epsilon,
			"The inline table starts below the flow table");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.test("Flow table nested in the first cell of an inline table", function (assert)
	{
		prepareDocument();

		let inlineTable = createTableForOverlap(2, 2, true);
		logicDocument.AddToContent(0, inlineTable);

		let flowTable = createTableForOverlap(1, 1, false);
		inlineTable.GetRow(0).GetCell(0).GetContent().AddToContent(0, flowTable);
		AscTest.Recalculate();

		assert.close(inlineTable.GetPageBounds(0).Top, 20, epsilon,
			"The table does not move below a flow table it contains");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	// A footnote finds its document only in the document editor
	let isDocumentEditor;

	QUnit.module("Inline table after a flow table: footnotes", {
		beforeEach : function()
		{
			isDocumentEditor = editor.isDocumentEditor;
			editor.isDocumentEditor = true;
		},
		afterEach : function()
		{
			AscTest.ClearDocument();
			AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
			editor.isDocumentEditor = isDocumentEditor;
		}
	});

	function addFootnoteToCell(table, rowIndex, cellIndex)
	{
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.MoveCursorToParagraph(table.GetRow(rowIndex).GetCell(cellIndex).GetContent().GetElement(0), false);
		let footnote = logicDocument.AddFootnote();
		AscTest.AddTextToParagraph(footnote.GetElement(0), "Footnote");
		logicDocument.SetDocPosType(docpostype_Content);
	}

	QUnit.test("Footnote in the first row of an inline table moved below a flow table", function (assert)
	{
		prepareDocument();

		let flowTable   = createTableForOverlap(2, 2, false);
		let inlineTable = createTableForOverlap(2, 2, true);
		logicDocument.AddToContent(0, flowTable);
		logicDocument.AddToContent(1, inlineTable);
		addFootnoteToCell(inlineTable, 0, 0);
		AscTest.Recalculate();

		assert.close(inlineTable.GetPageBounds(0).Top, flowTable.GetPageBounds(0).Bottom, epsilon,
			"The inline table starts below the flow table");
		assert.strictEqual(logicDocument.Footnotes.Pages[0].Columns[0].Elements.length, 1,
			"The footnote is on the page once");
	});

	QUnit.test("Footnote in a nested inline table moved below a nested flow table", function (assert)
	{
		prepareDocument();

		let outerTable = AscTest.CreateTable(1, 1, [50]);
		logicDocument.AddToContent(0, outerTable);

		let cellContent = outerTable.GetRow(0).GetCell(0).GetContent();
		let flowTable   = createTableForOverlap(2, 2, false);
		let inlineTable = createTableForOverlap(2, 2, true);
		cellContent.AddToContent(0, flowTable);
		cellContent.AddToContent(1, inlineTable);
		addFootnoteToCell(inlineTable, 0, 0);
		AscTest.Recalculate();

		assert.close(inlineTable.GetPageBounds(0).Top, flowTable.GetPageBounds(0).Bottom, epsilon,
			"The nested inline table starts below the nested flow table");
		assert.strictEqual(logicDocument.Footnotes.Pages[0].Columns[0].Elements.length, 1,
			"The footnote is on the page once");
	});

	QUnit.module("Inline table after a floating drawing");

	// A paragraph of one line with a floating drawing that starts 1 mm below the paragraph, that is 1 mm below the
	// top of the table that follows the paragraph
	function prepareDrawingBeforeTable(wrappingType, drawingX, tableGrid)
	{
		prepareDocument();

		let p = AscTest.CreateParagraph();
		p.SetParagraphSpacing({Before : 0, After : 0, LineRule : linerule_Auto, Line : 1});
		logicDocument.AddToContent(0, p);

		let drawing = AscTest.CreateImage(30, 25);
		let run     = new AscWord.CRun();
		p.AddToContent(0, run);
		run.AddToContent(0, drawing);
		drawing.Set_DrawingType(drawing_Anchor);
		drawing.Set_Distance(0, 0, 0, 0);
		drawing.Set_WrappingType(wrappingType);
		drawing.Set_PositionH(Asc.c_oAscRelativeFromH.Column, false, drawingX);
		drawing.Set_PositionV(Asc.c_oAscRelativeFromV.Paragraph, false, AscTest.FontHeight + 1);

		let table = AscTest.CreateTable(2, 2, tableGrid);
		AscTest.RemoveTableBorders(table);
		logicDocument.AddToContent(1, table);
		AscTest.Recalculate();
		return {drawing : drawing, table : table};
	}

	QUnit.test("Inline table and a drawing that starts inside its first row", function (assert)
	{
		const wrappingTypes = [
			[WRAPPING_TYPE_SQUARE, "square"],
			[WRAPPING_TYPE_TOP_AND_BOTTOM, "top and bottom"]
		];
		for (let index = 0; index < wrappingTypes.length; ++index)
		{
			let objects = prepareDrawingBeforeTable(wrappingTypes[index][0], 0, [30, 30]);
			let drawingBottom = objects.drawing.Y + 25;
			assert.close(objects.drawing.Y, 20 + AscTest.FontHeight + 1, epsilon, "The drawing stays at its position");
			assert.close(objects.table.GetPageBounds(0).Top, drawingBottom, epsilon,
				"Wrapping " + wrappingTypes[index][1] + ": the table starts below the drawing");
		}

		let objects = prepareDrawingBeforeTable(WRAPPING_TYPE_NONE, 0, [30, 30]);
		assert.close(objects.table.GetPageBounds(0).Top, 20 + AscTest.FontHeight, epsilon,
			"No wrapping: the table does not move");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.test("Inline table and a drawing beside it", function (assert)
	{
		let objects = prepareDrawingBeforeTable(WRAPPING_TYPE_SQUARE, 32, [15, 15]);
		assert.close(objects.table.GetPageBounds(0).Top, 20 + AscTest.FontHeight, epsilon,
			"Square wrapping: a drawing beside the table does not move it");

		objects = prepareDrawingBeforeTable(WRAPPING_TYPE_TOP_AND_BOTTOM, 32, [15, 15]);
		assert.close(objects.table.GetPageBounds(0).Top, objects.drawing.Y + 25, epsilon,
			"Top and bottom wrapping: no text beside the drawing, the table starts below it");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});

	QUnit.test("Drawing anchored in the first cell of an inline table", function (assert)
	{
		prepareDocument();

		let table = AscTest.CreateTable(2, 2, [30, 30]);
		AscTest.RemoveTableBorders(table);
		logicDocument.AddToContent(0, table);

		let drawing = AscTest.CreateImage(30, 25);
		let run     = new AscWord.CRun();
		table.GetRow(0).GetCell(0).GetContent().GetElement(0).AddToContent(0, run);
		run.AddToContent(0, drawing);
		drawing.Set_DrawingType(drawing_Anchor);
		drawing.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		drawing.Set_PositionH(Asc.c_oAscRelativeFromH.Column, false, 0);
		drawing.Set_PositionV(Asc.c_oAscRelativeFromV.Paragraph, false, 2);
		AscTest.Recalculate();

		assert.close(table.GetPageBounds(0).Top, 20, epsilon, "The table does not move below a drawing it contains");

		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
	});
});
