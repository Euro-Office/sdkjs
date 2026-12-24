/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	
	function fillDocument()
	{
		AscTest.ClearDocument();
		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(400, 400);
		sectPr.SetPageMargins(50, 50, 50, 50);
		for (let i = 0; i < 20; ++i)
		{
			let paragraph = AscTest.CreateParagraph();
			paragraph.SetParagraphSpacing({Before : 150});
			logicDocument.PushToContent(paragraph);
		}
		return sectPr;
	}
	
	function recalculateFirstPage()
	{
		// x2t recalculates synchronously
		let old = window["NATIVE_EDITOR_ENJINE_SYNC_RECALC"];
		window["NATIVE_EDITOR_ENJINE_SYNC_RECALC"] = true;
		try
		{
			logicDocument.RecalculateAllAtOnce(true, 1, true);
		}
		finally
		{
			window["NATIVE_EDITOR_ENJINE_SYNC_RECALC"] = old;
		}
	}
	
	QUnit.module("Recalculation that stops after the first page");
	
	QUnit.test("The rest of the document is not laid out", function (assert)
	{
		fillDocument();
		recalculateFirstPage();
		assert.ok(logicDocument.Pages.length <= 3, "Pages laid out: " + logicDocument.Pages.length);
	});
	
	QUnit.test("A footer with the total page count needs the whole document", function (assert)
	{
		let sectPr = fillDocument();
		let footer = new AscCommonWord.CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.DrawingDocument, AscCommon.hdrftr_Footer);
		sectPr.Set_Footer_Default(footer);
		let paragraph = AscTest.CreateParagraph();
		footer.GetContent().AddToContent(0, paragraph);
		let run = new AscWord.CRun();
		run.AddToContent(0, new AscWord.CRunPagesCount(1));
		paragraph.AddToContent(0, run);
		
		recalculateFirstPage();
		assert.ok(logicDocument.Pages.length > 3, "Pages laid out: " + logicDocument.Pages.length);
	});
});
