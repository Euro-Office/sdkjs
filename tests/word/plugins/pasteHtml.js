/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	QUnit.module("PasteHtml plugin method");

	let logicDocument = AscTest.CreateLogicDocument();
	AscTest.Editor.WordControl.m_oDrawingDocument.m_oLogicDocument = logicDocument;
	AscTest.Editor.WordControl.m_oLogicDocument = logicDocument;
	AscCommon.PasteProcessor.prototype._Prepeare_recursive = function () {};
	AscCommon.g_font_loader.CheckFontsNeedLoading = function () {};

	QUnit.test("PasteHtml pastes formatted text and runs no handlers of the HTML", function (assert)
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.MoveCursorToStartPos();

		let done = assert.async();
		let html = '<p><b>Hello</b> <i>world</i></p><p>Second</p>' +
			'<details open ontoggle="window.__pasteHandlerRan = 1"><summary>S</summary></details>';
		AscTest.Editor._pluginMethod_PasteHtml(html, function ()
		{
			// a handler of the pasted HTML would run asynchronously
			setTimeout(function ()
			{
				let texts = [];
				for (let i = 0; i < logicDocument.GetElementsCount(); ++i)
				{
					let element = logicDocument.GetElement(i);
					texts.push(element.GetText ? element.GetText().trim() : "");
				}
				assert.ok(texts.join("|").indexOf("Hello world") >= 0, "the first paragraph is pasted");
				assert.ok(texts.join("|").indexOf("Second") >= 0, "the second paragraph is pasted");

				let bold = null;
				logicDocument.GetElement(0).CheckRunContent(function (run)
				{
					if (bold === null && run.GetText && run.GetText().indexOf("Hello") >= 0)
						bold = run.Get_CompiledPr(false).Bold;
				});
				assert.strictEqual(bold, true, "formatting is kept");

				assert.strictEqual(window.__pasteHandlerRan, undefined, "handlers of the pasted HTML do not run");
				assert.strictEqual(document.getElementById("pmpastehtml"), null, "nothing is left in the page");
				done();
			}, 500);
		});
	});
});
