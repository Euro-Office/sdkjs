/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// An empty paragraph that ends a section is attached to the end of the previous element and adds no height. With
// w:pageBreakBefore it starts a new page instead: a page that holds only such a paragraph (for example a page with its
// own page style and no text) must not be lost.
$(function ()
{
	let logicDocument = AscTest.CreateLogicDocument();

	// Three paragraphs: the empty second one ends the first section, the third one is the only paragraph of the final
	// continuous section. The page break before of the second paragraph is set directly or through its style.
	function initDocument(pageBreakBefore, pageBreakBeforeByStyle, lastPageBreakBefore, firstEndsWithPageBreak)
	{
		AscTest.ClearDocument();

		let finalSectPr = AscTest.GetFinalSection();
		finalSectPr.SetPageSize(400, 400);
		finalSectPr.SetPageMargins(50, 50, 50, 50);
		finalSectPr.SetType(Asc.c_oAscSectionBreakType.Continuous);

		let paragraphs = [];
		for (let i = 0; i < 3; ++i)
		{
			let p = AscTest.CreateParagraph();
			logicDocument.AddToContent(i, p);
			if (1 !== i)
			{
				let run = AscTest.AddTextToParagraph(p, "Paragraph " + i);
				if (0 === i && firstEndsWithPageBreak)
					run.AddToContent(run.GetElementsCount(), new AscWord.CRunBreak(AscWord.break_Page));
			}
			paragraphs.push(p);
		}

		let sectPr = new AscWord.SectPr(logicDocument);
		sectPr.SetPageSize(400, 400);
		sectPr.SetPageMargins(50, 50, 50, 50);
		sectPr.SetType(Asc.c_oAscSectionBreakType.Continuous);
		paragraphs[1].SetSectionPr(sectPr);

		if (pageBreakBeforeByStyle)
		{
			let style = AscTest.CreateParagraphStyle();
			style.SetParaPr(AscWord.CParaPr.fromObject({PageBreakBefore : true}));
			paragraphs[1].SetPStyle(style.GetId());
		}
		paragraphs[1].Set_PageBreakBefore(pageBreakBefore);
		paragraphs[2].Set_PageBreakBefore(lastPageBreakBefore);

		AscTest.Recalculate();
		return paragraphs;
	}

	function getLastPage(paragraph)
	{
		return paragraph.GetAbsolutePage(paragraph.GetPagesCount() - 1);
	}

	QUnit.module("Empty paragraph with a section break and a page break before", {
		afterEach : function()
		{
			AscTest.ClearDocument();
			AscTest.GetFinalSection().SetType(Asc.c_oAscSectionBreakType.NextPage);
		}
	});

	QUnit.test("Without a page break before the paragraph is attached to the previous one", function (assert)
	{
		let p = initDocument(undefined, false, undefined);
		assert.strictEqual(getLastPage(p[1]), 0, "The section ends on the first page");
		assert.strictEqual(getLastPage(p[2]), 0, "The continuous section goes on on the first page");
		assert.strictEqual(logicDocument.GetPagesCount(), 1, "One page");
	});

	QUnit.test("Page break before", function (assert)
	{
		let p = initDocument(true, false, undefined);
		assert.strictEqual(getLastPage(p[0]), 0, "The first paragraph is on the first page");
		assert.strictEqual(getLastPage(p[1]), 1, "The empty paragraph starts the second page");
		assert.strictEqual(getLastPage(p[2]), 1, "The continuous section goes on on the second page");
		assert.strictEqual(logicDocument.GetPagesCount(), 2, "Two pages");
	});

	QUnit.test("Page break before from the paragraph style", function (assert)
	{
		let p = initDocument(undefined, true, undefined);
		assert.strictEqual(getLastPage(p[1]), 1, "The empty paragraph starts the second page");
		assert.strictEqual(getLastPage(p[2]), 1, "The continuous section goes on on the second page");
		assert.strictEqual(logicDocument.GetPagesCount(), 2, "Two pages");
	});

	QUnit.test("Page that holds only the empty paragraph", function (assert)
	{
		let p = initDocument(true, false, true);
		assert.strictEqual(getLastPage(p[1]), 1, "The empty paragraph is on the second page");
		assert.strictEqual(getLastPage(p[2]), 2, "The next paragraph starts the third page");
		assert.strictEqual(logicDocument.GetPagesCount(), 3, "The page of the empty paragraph is kept");
	});

	QUnit.test("Page break at the end of the previous paragraph", function (assert)
	{
		let p = initDocument(true, false, undefined, true);
		assert.strictEqual(getLastPage(p[0]), 0, "The first paragraph ends with the page break on the first page");
		assert.strictEqual(getLastPage(p[1]), 1, "The empty paragraph starts the second page");
		assert.strictEqual(getLastPage(p[2]), 1, "The continuous section goes on on the second page");
		assert.strictEqual(logicDocument.GetPagesCount(), 2, "Two pages, no blank page");
	});
});
