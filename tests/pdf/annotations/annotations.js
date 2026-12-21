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
	AscTest.Editor.IsEditFieldsMode = function () { return false; };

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

	// a test that leaves the history off must not fail the tests after it
	function resetHistory()
	{
		AscCommon.History.TurnOffHistory = 0;
		AscCommon.History.UndoRedoInProgress = false;
		AscCommon.g_oTableId.TurnOn();
	}

	QUnit.module("PDF annotations", {beforeEach : resetHistory});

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
		assert.ok(AscCommon.History.IsOn(), "History is on after setting no rich content");
		annot.private_UpdateRichContent();
		assert.ok(AscCommon.History.IsOn(), "History is on after a rebuild");
	});

	QUnit.test("A line caption without text keeps the history on", function (assert)
	{
		let line = addAnnot(AscPDF.ANNOTATIONS_TYPES.Line);
		line.SetLinePoints([110, 110, 190, 140]);
		line.SetDoCaption(true);
		assert.ok(AscCommon.History.IsOn(), "History is on");
	});

	QUnit.test("Changing a polygon without rectangle differences keeps the history on", function (assert)
	{
		let polygon = AscBuilder.Pdf.Api.CreatePolygonAnnot([100, 100, 200, 200], [{x : 100, y : 100}, {x : 200, y : 100}, {x : 150, y : 200}]);
		pdfDoc.AddAnnot(polygon.private_GetImpl(), 0);
		polygon.SetRect([90, 90, 210, 210]);
		assert.ok(AscCommon.History.IsOn(), "History is on");
	});

	QUnit.test("Undoing a border effect on a text note keeps undo working", function (assert)
	{
		let note = AscBuilder.Pdf.Api.CreateTextAnnot([100, 100, 120, 120]);
		pdfDoc.AddAnnot(note.private_GetImpl(), 0);
		AscCommon.History.Create_NewPoint();
		note.SetBorderEffectIntensity(1);
		pdfDoc.DoUndo();
		assert.notOk(AscCommon.History.UndoRedoInProgress, "The undo has finished");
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

	QUnit.test("A link with a zero border is not drawn from its stream", function (assert)
	{
		let link = addAnnot(AscPDF.ANNOTATIONS_TYPES.Link);
		link._bDrawFromStream = true;
		link.SetBorderWidth(2);
		assert.ok(link.IsNeedDrawFromStream(), "A bordered link is drawn from its stream");
		link.SetBorderWidth(0);
		assert.notOk(link.IsNeedDrawFromStream(), "A link without border is not");
	});

	// The stamp render needs the stamps JSON, which the test editor does not load
	function createStamp(date)
	{
		let createRender = pdfDoc.CreateStampRender;
		pdfDoc.CreateStampRender = function () { return {Width : 10, Height : 5, m_oPen : {Size : 1}, m_aStack : [{draw : function () {}}]}; };
		try
		{
			return AscBuilder.Pdf.Api.CreateStampAnnot([100, 100, 120, 120], AscPDF.STAMP_TYPES.SB_Draft, "Reviewer", date);
		}
		finally
		{
			pdfDoc.CreateStampRender = createRender;
		}
	}

	QUnit.test("A stamp created through the API uses the passed creation date", function (assert)
	{
		let date  = 1700000000000;
		let stamp = createStamp(date);
		assert.strictEqual(Number(stamp.GetCreationDate()), date, "Creation date is the passed one");
		assert.strictEqual(Number(stamp.GetModDate()), date, "Modification date is the passed one");
	});

	QUnit.test("A stamp created through the API without a date gets the current time", function (assert)
	{
		let before = Date.now();
		let stamp  = createStamp();
		let date   = Number(stamp.GetCreationDate());
		assert.ok(isFinite(date), "Creation date is set");
		assert.ok(date >= before && date <= Date.now(), "Creation date is the current time");
		assert.ok(isFinite(Number(stamp.GetModDate())), "Modification date is set");
	});

	QUnit.test("Reading the intent of a free text annotation returns its intent name", function (assert)
	{
		let annot = AscBuilder.Pdf.Api.CreateFreeTextAnnot([100, 100, 200, 150]);
		pdfDoc.AddAnnot(annot.private_GetImpl(), 0);
		assert.strictEqual(annot.GetIntent(), "freeText", "Default intent");
		annot.SetIntent("freeTextCallout");
		assert.strictEqual(annot.GetIntent(), "freeTextCallout", "Callout intent");
	});

	QUnit.test("Reading the callout of a free text annotation returns its points", function (assert)
	{
		let annot = AscBuilder.Pdf.Api.CreateFreeTextAnnot([100, 100, 200, 150]);
		pdfDoc.AddAnnot(annot.private_GetImpl(), 0);
		annot.SetCallout([{x : 10, y : 20}, {x : 30, y : 40}, {x : 50, y : 60}]);
		assert.deepEqual(annot.GetCallout(), [{x : 10, y : 20}, {x : 30, y : 40}, {x : 50, y : 60}], "Callout points are read in x/y pairs");
	});

	QUnit.test("Reading the unison state of a radiobutton field does not change it", function (assert)
	{
		// Creating a form looks up the name among all registered objects, the test page has no table of them
		AscCommon.g_oTableId.m_aPairs = AscCommon.g_oTableId.m_aPairs || {};
		let field = AscBuilder.Pdf.Api.CreateRadiobuttonField([100, 100, 120, 120]);
		field.SetCheckInUnison(true);
		assert.strictEqual(field.IsCheckInUnison(), true, "Unison is on");
		field.IsCheckInUnison();
		assert.strictEqual(field.Field.IsRadiosInUnison(), true, "Reading it did not reset it");
	});

	QUnit.test("A dash pattern with a zero value is accepted", function (assert)
	{
		let annot = AscBuilder.Pdf.Api.CreateFreeTextAnnot([100, 100, 200, 150]);
		pdfDoc.AddAnnot(annot.private_GetImpl(), 0);
		assert.strictEqual(annot.SetDashPattern([0, 3]), true, "The pattern is accepted");
		assert.deepEqual(annot.GetDashPattern(), [0, 3], "The pattern is applied");
		assert.throws(function () { annot.SetDashPattern([0, "a"]); }, "A non-numeric value after a zero is rejected");
	});

	QUnit.test("A point at the origin is accepted", function (assert)
	{
		let polygon = AscBuilder.Pdf.Api.CreatePolygonAnnot([0, 0, 200, 200], [{x : 0, y : 0}, {x : 200, y : 0}, {x : 100, y : 200}]);
		assert.ok(polygon, "The polygon is created with a point at x 0 and y 0");
	});

	QUnit.test("A dash pattern that is not an array of numbers is rejected and the old pattern stays", function (assert)
	{
		let annot = AscBuilder.Pdf.Api.CreateFreeTextAnnot([100, 100, 200, 150]);
		pdfDoc.AddAnnot(annot.private_GetImpl(), 0);
		annot.SetDashPattern([3, 2]);
		[[3, null], [3, undefined], [3, ""], [3, NaN], "3,2", null].forEach(function (pattern)
		{
			assert.throws(function () { annot.SetDashPattern(pattern); }, "Rejected: " + String(pattern));
			assert.deepEqual(annot.GetDashPattern(), [3, 2], "The old pattern stays: " + String(pattern));
		});
	});

	QUnit.test("A stamp created through the API with creation date 0 keeps it", function (assert)
	{
		let stamp = createStamp(0);
		assert.strictEqual(Number(stamp.GetCreationDate()), 0, "Creation date is 0");
		assert.strictEqual(Number(stamp.GetModDate()), 0, "Modification date is 0");
	});

	QUnit.test("The stamp render shows the 1970 date for a creation date of 0, also stored as a string", function (assert)
	{
		let loadStamps  = Asc.editor.loadStampsJSON;
		let stamps      = AscPDF.STAMPS_JSON;
		let toLocale    = Date.prototype.toLocaleDateString;
		let type        = AscPDF.STAMP_TYPES.D_Approved;
		let rendered    = [];
		Asc.editor.loadStampsJSON = function () { return true; };
		AscPDF.STAMPS_JSON        = {};
		AscPDF.STAMPS_JSON[type]  = {};
		// Only the date formatting is observed: it receives the date and stops the render
		Date.prototype.toLocaleDateString = function () { rendered.push(this.getTime()); throw new Error("stop"); };
		try
		{
			[0, "0"].forEach(function (date)
			{
				try { pdfDoc.CreateStampRender(type, "Reviewer", date); } catch (e) { AscCommon.History.EndNoHistoryMode(); }
			});
		}
		finally
		{
			Date.prototype.toLocaleDateString = toLocale;
			Asc.editor.loadStampsJSON         = loadStamps;
			AscPDF.STAMPS_JSON                = stamps;
		}
		assert.deepEqual(rendered, [0, 0], "Both are formatted as the epoch");
	});

	QUnit.test("A stamp creation date that is not a valid timestamp is rejected", function (assert)
	{
		[NaN, Infinity, -Infinity, "1", 1e16, 1e21].forEach(function (date)
		{
			assert.throws(function () { createStamp(date); }, "Rejected: " + String(date));
		});
	});

	QUnit.test("A point with a coordinate that is not a finite number is rejected, 0 is accepted", function (assert)
	{
		let rect = [0, 0, 200, 200];
		[{x : NaN, y : 5}, {x : 5, y : NaN}, {x : Infinity, y : 5}, {x : 5, y : -Infinity}].forEach(function (point)
		{
			assert.throws(function () { AscBuilder.Pdf.Api.CreatePolygonAnnot(rect, [point, {x : 200, y : 0}, {x : 100, y : 200}]); }, "Rejected: " + JSON.stringify(point));
		});
		assert.ok(AscBuilder.Pdf.Api.CreatePolygonAnnot(rect, [{x : 0, y : 0}, {x : 200, y : 0}, {x : 0, y : 200}]), "0 coordinates are accepted");
	});
});
