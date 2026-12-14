/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	AscCommon.CViewer.prototype.createComponents = function(){};
	AscCommon.CViewer.prototype.resize = function(){};
	// no fonts are needed (the test page has no font files)
	AscPDF.CPDFDoc.prototype.checkDefaultFonts = function(){};
	AscTest.Editor.sync_SearchEndCallback = function(){};
	AscTest.Editor.sync_RemoveComment = function(){};
	AscTest.Editor.IsEditFieldsMode = function () { return false; };

	let viewer = new AscCommon.CViewer(null, AscTest.Editor);
	viewer.file = window["AscViewer"].createEmptyFile();
	viewer.file.pages = [{W : 612, H : 792, Dpi : 72, Rotate : 0, fonts : []}];
	viewer.pagesInfo.setCount(1);
	let pdfDoc = viewer.doc;
	AscTest.Editor.DocumentRenderer = viewer;
	AscTest.Editor.getDocumentRenderer = function () { return viewer; };
	AscTest.Editor.getPDFDoc = function () { return pdfDoc; };

	QUnit.module("PDF form fields");

	QUnit.test("A text field and a combo box hit-test the text rectangle", function (assert)
	{
		let rect = [20, 20, 80, 60];
		let mm   = 25.4 / 72;
		let text = pdfDoc.CreateField("Text", AscPDF.FIELD_TYPES.text, rect);
		let combo = pdfDoc.CreateField("Combo", AscPDF.FIELD_TYPES.combobox, rect);
		[text, combo].forEach(function (field)
		{
			assert.ok(field.hitInTextRectWord(50 * mm, 40 * mm), "A point inside is a hit");
			assert.notOk(field.hitInTextRectWord(90 * mm, 40 * mm), "A point outside is no hit");
		});
	});

	QUnit.test("A signature field can be written to a binary", function (assert)
	{
		let signature = pdfDoc.CreateField("Sign", AscPDF.FIELD_TYPES.signature, [20, 20, 80, 60]);
		assert.strictEqual(typeof signature.WriteToBinary, "function", "WriteToBinary is defined");
		signature.WriteToBinary({});
		assert.ok(true, "Writing does not throw");
	});
});
