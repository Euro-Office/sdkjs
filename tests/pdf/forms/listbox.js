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

	QUnit.module("PDF list box");

	QUnit.test("SyncValue fills the widget with its options", function (assert)
	{
		let listBox = pdfDoc.CreateField("ListBox", AscPDF.FIELD_TYPES.listbox, [20, 20, 80, 60]);
		pdfDoc.AddField(listBox, 0);
		listBox.AddOption("alpha");
		listBox.AddOption("beta");

		let turnOffHistory = AscCommon.History.TurnOffHistory;
		listBox.SyncValue();

		assert.strictEqual(AscCommon.History.TurnOffHistory, turnOffHistory, "history mode is restored");
		assert.strictEqual(listBox.content.GetElementsCount(), 2, "one paragraph per option");
	});
});
