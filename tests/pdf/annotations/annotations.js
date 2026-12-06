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

	let viewer = new AscCommon.CViewer(null, AscTest.Editor);
	viewer.file = window["AscViewer"].createEmptyFile();
	viewer.file.pages = [{W : 612, H : 792, Dpi : 72, Rotate : 0, fonts : []}];
	viewer.pagesInfo.setCount(1);
	let pdfDoc = viewer.doc;
	AscTest.Editor.DocumentRenderer = viewer;
	AscTest.Editor.getDocumentRenderer = function () { return viewer; };
	AscTest.Editor.getPDFDoc = function () { return pdfDoc; };

	function addAnnot(type)
	{
		let annot = AscPDF.CreateAnnotByProps({
			rect   : [100, 100, 200, 150],
			page   : 0,
			name   : AscCommon.CreateGUID(),
			type   : type,
			author : "Reviewer",
			hidden : false
		}, pdfDoc);
		pdfDoc.AddAnnot(annot, 0);
		return annot;
	}

	QUnit.module("PDF annotations");

	QUnit.test("A copied free text annotation keeps its intent", function (assert)
	{
		let annot = addAnnot(AscPDF.ANNOTATIONS_TYPES.FreeText);
		annot.SetIntent(AscPDF.FREE_TEXT_INTENT_TYPE.freeTextCallout);
		assert.strictEqual(annot.Copy().GetIntent(), AscPDF.FREE_TEXT_INTENT_TYPE.freeTextCallout, "Callout intent is copied");
	});

	QUnit.test("Rebuilding free text without rich content keeps the history on", function (assert)
	{
		let annot = addAnnot(AscPDF.ANNOTATIONS_TYPES.FreeText);
		annot.SetRichContents(undefined);
		assert.ok(AscCommon.History.IsOn(), "History is on before");
		annot.private_UpdateRichContent();
		assert.ok(AscCommon.History.IsOn(), "History is on after");
	});

	QUnit.test("The fill of a shape annotation can be removed", function (assert)
	{
		let annot = addAnnot(AscPDF.ANNOTATIONS_TYPES.Square);
		annot.SetFillColor([1, 0, 0]);
		assert.notOk(annot.spPr.Fill.isNoFill(), "Red fill is set");
		annot.SetFillColor(undefined);
		assert.ok(annot.spPr.Fill.isNoFill(), "Fill is removed");
		assert.strictEqual(annot.GetFillColor(), undefined, "No fill color is stored");
	});
});
