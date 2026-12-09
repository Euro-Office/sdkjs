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
	const logicDocument = AscTest.CreateLogicDocument()
	
	function setupDocument()
	{
		AscTest.ClearDocument();
		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(400, 820);
		sectPr.SetPageMargins(10, 10, 10, 10);
	}
	
	
	QUnit.module("Test various situations with breaking table on pages", {
		beforeEach : function()
		{
			setupDocument();
		}
	});
	
	QUnit.test("Test page break because of bottom border width", function (assert)
	{
		let table = AscTest.CreateTable(4, 3);
		logicDocument.PushToContent(table);
		
		AscTest.RemoveTableBorders(table);
		
		table.GetRow(0).SetHeight(50, Asc.linerule_AtLeast);
		table.GetRow(1).SetHeight(50, Asc.linerule_AtLeast);
		table.GetRow(2).SetHeight(50, Asc.linerule_AtLeast);
		table.GetRow(3).SetHeight(50, Asc.linerule_AtLeast);
		
		AscTest.Recalculate();
		assert.strictEqual(table.GetPagesCount(), 1, "Should be 1 page");
		
		table.GetRow(0).SetHeight(700, Asc.linerule_AtLeast);
		table.GetRow(1).SetHeight(50, Asc.linerule_AtLeast);
		table.GetRow(2).SetHeight(45, Asc.linerule_AtLeast);
		AscTest.Recalculate();
		assert.strictEqual(table.GetPagesCount(), 2, "Should be 2 pages");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 3, "Check that page breaks on the 4-th row");
		
		table.SelectRows(2, 2);
		table.Set_Props({
			CellBorders : {Bottom : AscWord.CBorder.FromObject({Value : border_Single, Size : 10, Space : 0})}
		});
		table.RemoveSelection();
		AscTest.Recalculate();
		assert.ok(true, "Increase the thickness of the bottom border of the second row");
		assert.strictEqual(table.GetPagesCount(), 2, "Should be 2 pages");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 2, "Check that page breaks on the 3-th row");
	});
	
	QUnit.test("Test page break of a float table in a special case (bug 57159)", function (assert)
	{
		// Таблица имеет прилегание по вертикали к параграфу с некоторым смещением и не убирается целиком на странице
		let table = AscTest.CreateTable(8, 3);
		logicDocument.AddToContent(0, table);
		AscTest.RemoveTableBorders(table);
		
		table.SetInline(false);
		table.SetPositionH(Asc.c_oAscHAnchor.Page, false, 0);
		table.SetPositionV(Asc.c_oAscVAnchor.Text, false, 0);
		
		for (let iRow = 0, nRows = table.GetRowsCount(); iRow < nRows; ++iRow)
		{
			table.GetRow(iRow).SetHeight(50, Asc.linerule_AtLeast);
		}
		
		AscTest.Recalculate();
		assert.strictEqual(table.GetPagesCount(), 1, "Should be 1 page");
		
		table.SetPositionV(Asc.c_oAscVAnchor.Text, false, 605);
		AscTest.Recalculate();
		assert.strictEqual(table.GetPagesCount(), 2, "Should be 1 page");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 3, "Check that page breaks on the 4-th row");
		
		table.SetPositionV(Asc.c_oAscVAnchor.Text, false, 505);
		AscTest.Recalculate();
		assert.strictEqual(table.GetPagesCount(), 2, "Should be 1 page");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 5, "Check that page breaks on the 4-th row");
	});
	
	QUnit.test("Page break before table and table breaks on the second page (bug 75532)", function (assert)
	{
		let paragraph = AscTest.CreateParagraph();
		paragraph.Add(new AscWord.CRunBreak(AscWord.break_Page));
		logicDocument.AddToContent(0, paragraph);

		let table = AscTest.CreateTable(2, 2);
		AscTest.RemoveTableBorders(table);
		AscTest.RemoveTableMargins(table);
		logicDocument.AddToContent(1, table);
		AscTest.MergeTableCells(table, 0, 0, 0, 1);
		
		let cellContent = table.GetRow(0).GetCell(1).GetContent();
		paragraph = cellContent.GetElement(0);
		paragraph.SetParagraphSpacing({After : 80, Before : 0, LineRule : linerule_Auto, Line : 1});
		paragraph = AscTest.CreateParagraph();
		paragraph.SetParagraphSpacing({After : 700, Before : 0, LineRule : linerule_Auto, Line : 1});
		cellContent.AddToContent(1, paragraph);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), true, "First page should be empty");
		assert.strictEqual(table.GetPagesCount(), 3, "Check page count");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 0, "Check first row for page 1");
		assert.strictEqual(table.GetPage(1).GetLastRow(), 0, "Check last row for page 1");
		assert.strictEqual(table.GetPage(2).GetFirstRow(), 0, "Check first row for page 2");
		assert.strictEqual(table.GetPage(2).GetLastRow(), 1, "Check last row for page 2");
	});
	
	function addTableWithPageBreakBefore(pos, rowIndex, cellIndex)
	{
		let table = AscTest.CreateTable(2, 2);
		AscTest.RemoveTableBorders(table);
		logicDocument.AddToContent(pos, table);
		table.GetRow(rowIndex).GetCell(cellIndex).GetContent().GetElement(0).Set_PageBreakBefore(true);
		return table;
	}
	
	QUnit.test("Page break before the first paragraph of the first cell starts the table on a new page", function (assert)
	{
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		let table = addTableWithPageBreakBefore(1, 0, 0);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), true, "First page of the table should be empty");
		assert.strictEqual(table.GetPagesCount(), 2, "Check page count");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 0, "The whole table should be on the second page");
		assert.strictEqual(table.GetPage(1).GetLastRow(), 1, "The whole table should be on the second page");
	});
	
	QUnit.test("No page break before a table that is the first element of the document", function (assert)
	{
		let table = addTableWithPageBreakBefore(0, 0, 0);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), false, "First page of the table should not be empty");
		assert.strictEqual(table.GetPagesCount(), 1, "Check page count");
	});
	
	QUnit.test("Page break before a paragraph of the second row does not move the table", function (assert)
	{
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		let table = addTableWithPageBreakBefore(1, 1, 0);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), false, "First page of the table should not be empty");
		assert.strictEqual(table.GetPagesCount(), 1, "Check page count");
	});
	
	QUnit.test("Page break before a paragraph of another cell of the first row does not move the table", function (assert)
	{
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		let table = addTableWithPageBreakBefore(1, 0, 1);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), false, "First page of the table should not be empty");
		assert.strictEqual(table.GetPagesCount(), 1, "Check page count");
	});
	
	function addSectionBreakBeforeTable(type)
	{
		let paragraph = AscTest.CreateParagraph();
		AscTest.AddTextToParagraph(paragraph, "Text");
		logicDocument.AddToContent(0, paragraph);
		
		let sectPr = new AscWord.SectPr();
		sectPr.SetPageSize(400, 820);
		sectPr.SetPageMargins(10, 10, 10, 10);
		paragraph.SetSectionPr(sectPr);
		AscTest.GetFinalSection().SetType(type);
		
		return addTableWithPageBreakBefore(1, 0, 0);
	}
	
	QUnit.test("No extra page break before a table after a next page section break", function (assert)
	{
		let table = addSectionBreakBeforeTable(Asc.c_oAscSectionBreakType.NextPage);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), false, "First page of the table should not be empty");
		assert.strictEqual(table.GetPagesCount(), 1, "Check page count");
		assert.strictEqual(logicDocument.GetPagesCount(), 2, "The table starts the second page of the document");
	});
	
	QUnit.test("Page break before a table after a continuous section break", function (assert)
	{
		let table = addSectionBreakBeforeTable(Asc.c_oAscSectionBreakType.Continuous);
		
		AscTest.Recalculate();
		assert.strictEqual(table.IsEmptyPage(0), true, "First page of the table should be empty");
		assert.strictEqual(table.GetPagesCount(), 2, "Check page count");
		
		AscTest.GetFinalSection().SetType(Asc.c_oAscSectionBreakType.NextPage);
	});
	
	QUnit.test("Footnote table with a row split across pages and a cell that ends on the first page", function (assert)
	{
		// The row of the table goes on to the next page in its first cell, while the second cell ends on the first
		// page. Placing the footnotes shifts the table on each page, the second cell has nothing to shift on the next
		// page (persian-footnotes.docx failed to open with "Cannot read properties of undefined (reading 'Shift')").
		let isDocumentEditor = editor.isDocumentEditor;
		editor.isDocumentEditor = true;
		
		let paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		AscTest.AddTextToParagraph(paragraph, "Text");
		
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.MoveCursorToParagraph(paragraph, false);
		let footnote = logicDocument.AddFootnote();
		logicDocument.SetDocPosType(docpostype_Content);
		
		let table = AscTest.CreateTable(1, 2);
		AscTest.RemoveTableBorders(table);
		footnote.AddToContent(1, table);
		footnote.AddToContent(2, AscTest.CreateParagraph());
		
		let longCell = table.GetRow(0).GetCell(0).GetContent();
		for (let i = 0; i < 100; ++i)
		{
			let p = AscTest.CreateParagraph();
			longCell.AddToContent(longCell.GetElementsCount(), p);
			AscTest.AddTextToParagraph(p, "Line " + i);
		}
		let shortCell = table.GetRow(0).GetCell(1).GetContent();
		AscTest.AddTextToParagraph(shortCell.GetElement(0), "Short");
		
		try
		{
			AscTest.Recalculate();
		}
		finally
		{
			editor.isDocumentEditor = isDocumentEditor;
		}
		
		assert.ok(table.GetPagesCount() >= 2, "The table goes on to the next page");
		assert.strictEqual(table.GetPage(1).GetFirstRow(), 0, "Its only row is split across the pages");
		assert.strictEqual(table.IsEmptyPage(0), false, "The row starts on the first page");
		assert.strictEqual(shortCell.GetPagesCount(), 1, "The second cell ends on the first page");
		assert.ok(longCell.GetPagesCount() >= 2, "The first cell goes on to the next page");
	});
	
});
