/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();

	QUnit.module("Shared editor fixes");

	function DrawArrow(scale, lineLength, isTail)
	{
		const points = [];
		const path = new AscFormat.Path();
		path.stroke = true;
		path.ArrPathCommand = [{id : AscFormat.moveTo, X : 0, Y : 0}, {id : AscFormat.lineTo, X : lineLength, Y : 0}];
		path.ArrPathCommandInfo = path.ArrPathCommand;

		const drawer = Object.create(AscCommon.CShapeDrawer.prototype);
		drawer.Graphics = {
			isTrack          : function () { return false; },
			p_dash           : function () {},
			m_oContext       : {lineWidth : 0.01},
			m_oFullTransform : new AscCommon.CMatrix()
		};
		drawer.Graphics.m_oFullTransform.Scale(scale, scale);
		drawer.Shape = {getGeometry : function () { return {pathLst : [path]}; }};
		const arrow = new AscFormat.EndArrow();
		arrow.type = AscFormat.LineEndType.Arrow;
		drawer.Ln = isTail ? {tailEnd : arrow} : {headEnd : arrow};
		drawer._m = drawer._l = function (x, y) { points.push({x : x, y : y}); };
		drawer._s = drawer._e = drawer.ds = drawer.CheckDash = function () {};
		drawer.drawArrows();
		return points;
	}

	QUnit.test("Arrow of a thin line keeps its size relative to the page", function (assert)
	{
		const scale = AscCommon.g_dKoef_mm_to_pix;
		const normal = DrawArrow(scale, 100);
		const zoomed = DrawArrow(scale * 4, 100);
		assert.strictEqual(normal.length, 3, "The arrow is drawn");
		assert.ok(Math.abs(normal[1].x) < 0.001 && Math.abs(normal[1].y) < 0.001, "The tip is at the start of the line");
		assert.ok(normal[0].x > 1, "The arrow is visible");
		assert.ok(Math.abs(normal[0].x - zoomed[0].x) < 0.001, "The arrow has the same length on the page at 400%");
	});

	QUnit.test("Arrow is drawn on a line that is shorter than the arrow", function (assert)
	{
		const scale = AscCommon.g_dKoef_mm_to_pix * 4;
		const head = DrawArrow(scale, 0.5);
		assert.strictEqual(head.length, 3, "Arrow at the start");
		assert.ok(head.length && head[0].x > head[1].x, "It points away from the line");
		const tail = DrawArrow(scale, 0.5, true);
		assert.strictEqual(tail.length, 3, "Arrow at the end");
		assert.ok(tail.length && tail[0].x < tail[1].x, "It points away from the line");
		assert.strictEqual(DrawArrow(scale, 0).length, 0, "Line without a length");
	});

	QUnit.test("Start and end point of a path", function (assert)
	{
		const path = new AscFormat.Path();
		assert.strictEqual(path.getStartPoint(), null, "Start of an empty path");
		assert.strictEqual(path.getEndPoint(), null, "End of an empty path");

		path.ArrPathCommand = [
			{id : AscFormat.moveTo, X : 1, Y : 2},
			{id : AscFormat.bezier4, X0 : 3, Y0 : 4, X1 : 5, Y1 : 6, X2 : 7, Y2 : 8}
		];
		assert.deepEqual(path.getStartPoint(), {x : 1, y : 2}, "Start of a curve");
		assert.deepEqual(path.getEndPoint(), {x : 7, y : 8}, "End of a curve");
	});

	function CreateRecorder(macros)
	{
		const api = {
			editorId               : AscCommon.c_oEditorId.Word,
			data                   : macros,
			macros                 : {GetData : function () { return api.data; }},
			asc_setMacros          : function (data) { api.data = data; },
			asc_registerCallback   : function () {},
			asc_unregisterCallback : function () {},
			sendEvent              : function () {}
		};
		return {api : api, recorder : new AscCommon.MacroRecorder(api)};
	}

	QUnit.test("A recorded macro becomes the current macro", function (assert)
	{
		const first = CreateRecorder("");
		first.recorder.start();
		first.recorder.stop();
		assert.strictEqual(JSON.parse(first.api.data)["current"], 0, "First macro of the document");

		first.recorder.start();
		first.recorder.stop();
		const data = JSON.parse(first.api.data);
		assert.strictEqual(data["macrosArray"].length, 2, "The first macro is kept");
		assert.strictEqual(data["current"], 1, "Second macro of the document");
	});

	QUnit.test("Recording an equation adds nothing to the history", function (assert)
	{
		logicDocument.StartAction(0);
		const point = AscCommon.History.Points[AscCommon.History.Index];
		const itemsCount = point.Items.length;
		const state = CreateRecorder("");
		state.recorder.start();
		state.recorder.addStepData(AscDFH.historydescription_Document_AddMath, c_oAscMathType.FractionVertical);
		state.recorder.stop();
		assert.ok(JSON.parse(state.api.data)["macrosArray"][0]["value"].includes("AddMathEquation"), "The equation is recorded");
		assert.strictEqual(point.Items.length, itemsCount, "No history changes");
		assert.ok(AscCommon.History.Is_On(), "The history is on again");
		logicDocument.FinalizeAction();
	});

	QUnit.test("Text direction of an input follows the first strong character", function (assert)
	{
		function GetDirection(text)
		{
			const element = document.createElement("input");
			element.value = text;
			AscCommon.applyElementDirection(element);
			return element.dir || element.style.direction;
		}

		assert.strictEqual(GetDirection("abc \u05D0\u05D1"), "ltr", "Latin text with Hebrew at the end");
		assert.strictEqual(GetDirection("\u05D0\u05D1 abc"), "rtl", "Hebrew text with Latin at the end");
		assert.strictEqual(GetDirection("12. \u0627\u0628"), "rtl", "Digits before Arabic text");
		assert.strictEqual(GetDirection("123"), "ltr", "Digits only");
		assert.strictEqual(GetDirection(""), "ltr", "Empty text");
	});

	QUnit.test("Date and time formats for Arabic (Egypt)", function (assert)
	{
		const formats = Asc.c_oAscDateTimeFormat[lcid_arEG];
		assert.ok(Array.isArray(formats), "The language has formats");
		assert.strictEqual(formats.length, Asc.c_oAscDateTimeFormat[lcid_arSA].length, "Presentation date fields pick formats by index");
		formats.forEach(function (format)
		{
			const datePr = new AscWord.CSdtDatePickerPr();
			datePr.SetLangId(lcid_arEG);
			datePr.SetDateFormat(format);
			datePr.SetFullDate("2026-12-24T15:04:05Z");
			assert.ok(datePr.ToString(), format);
		});
	});

	function LoadFontsWithEvents(blockType, withCallback)
	{
		const log = [];
		const loader = new AscCommon.CGlobalFontLoader();
		loader.put_Api({
			asyncFontsDocumentStartLoaded : function (type) { log.push(["start", type]); },
			asyncFontsDocumentEndLoaded   : function (type) { log.push(["end", type]); },
			sync_EndAction                : function (type, id) { log.push(["end", type, id]); }
		});
		loader.LoadDocumentFonts2([], blockType, withCallback ? function () { log.push(["callback"]); } : undefined);
		return log;
	}

	QUnit.test("Loading fonts with a callback ends the started action", function (assert)
	{
		const information = Asc.c_oAscAsyncActionType.Information;
		const loadFonts = Asc.c_oAscAsyncAction.LoadDocumentFonts;
		assert.deepEqual(LoadFontsWithEvents(information, true),
			[["start", information], ["end", information, loadFonts], ["callback"]], "The action ends once with its own type");
		assert.deepEqual(LoadFontsWithEvents(information, false),
			[["start", information], ["end", information]], "Loading without a callback is unchanged");
	});

	QUnit.test("Background loading keeps an image that is already loaded", function (assert)
	{
		const loader = AscCommon.g_image_loader;
		const src = "data:image/gif;base64,R0lGODlhAQABAAAAACwAAAAAAQABAAA=";
		const image = new AscFonts.CImage(src);
		image.Status = AscFonts.ImageLoadStatus.Complete;
		image.Image = {};
		loader.map_image_index[src] = image;
		loader.LoadImageAsync(src);
		assert.strictEqual(loader.map_image_index[src], image, "The image is not replaced");

		image.Image = null;
		const isRetried = function ()
		{
			const loadImageByUrl = loader.loadImageByUrl;
			loader.loadImageByUrl = function () {};
			loader.LoadImageAsync(src);
			loader.loadImageByUrl = loadImageByUrl;
			return loader.map_image_index[src] !== image;
		};
		assert.ok(isRetried(), "An image that failed is loaded again");
		delete loader.map_image_index[src];
	});

	function CreateFont(name, advance)
	{
		return {
			GetFamilyName   : function () { return name; },
			GetGIDByUnicode : function () { return 7; },
			GetStringGID    : function () { return true; },
			SetStringGID    : function () {},
			GetChar         : function () { return {fAdvanceX : advance}; }
		};
	}

	function GetGraphemeFontName(grapheme)
	{
		return AscFonts.GetFontNameByFontId(AscFonts.GetGraphemeFontId(grapheme));
	}

	QUnit.test("Single characters are measured with the requested font", function (assert)
	{
		const fontApplication = AscFonts.g_fontApplication;
		const loadFont = fontApplication.LoadFont;
		const measureFontSize = AscFonts.MEASURE_FONTSIZE;
		AscFonts.MEASURE_FONTSIZE = 576;
		// "Requested" is not installed, the font application picks "Picked" for it
		const fonts = {"Requested" : CreateFont("Picked", 1), "Other" : CreateFont("Other", 2)};
		fontApplication.LoadFont = function (name) { return fonts[name] || null; };
		try
		{
			const measurer = new AscCommon.CTextMeasurer();
			assert.strictEqual(GetGraphemeFontName(measurer.GetGraphemeByGid(7, "Requested", 0, 65)), "Picked", "Glyph index");
			assert.strictEqual(GetGraphemeFontName(measurer.GetGraphemeByUnicode(65, "Other", 0)), "Other", "Character");
			assert.strictEqual(GetGraphemeFontName(measurer.GetGraphemeByUnicode(65, "Requested", 0)), "Picked", "Character of a replaced font");
			assert.strictEqual(measurer.GetGraphemeByGid(7, "Missing", 0, 65), AscFonts.NO_GRAPHEME, "Font that can't be loaded");

			measurer.SetFontInternal("Requested", AscFonts.MEASURE_FONTSIZE, 0);
			const textPr = new AscWord.CTextPr();
			textPr.RFonts.SetAll("Other", -1);
			textPr.FontSize = AscFonts.MEASURE_FONTSIZE;
			textPr.Bold = textPr.Italic = false;
			measurer.SetTextPr(textPr);
			measurer.SetFontSlot(AscWord.fontslot_ASCII, 1);
			assert.strictEqual(GetGraphemeFontName(measurer.GetGraphemeByUnicode(65, "Other", 0)), "Other", "Character after text in the measuring size");
		}
		finally
		{
			fontApplication.LoadFont = loadFont;
			AscFonts.MEASURE_FONTSIZE = measureFontSize;
		}
	});

	QUnit.test("Form field format properties can be compared", function (assert)
	{
		const regular = new Asc.asc_CFieldRegularFormatProperty();
		const otherRegular = new Asc.asc_CFieldRegularFormatProperty();
		regular.asc_putRegExp("a");
		otherRegular.asc_putRegExp("b");
		regular.compare(otherRegular);
		assert.strictEqual(regular.asc_getRegExp(), null, "Different expressions");

		const special = new Asc.asc_CFieldSpecialFormatProperty();
		const otherSpecial = new Asc.asc_CFieldSpecialFormatProperty();
		special.asc_putFormat(1);
		otherSpecial.asc_putFormat(2);
		special.compare(otherSpecial);
		assert.strictEqual(special.asc_getFormat(), null, "Different special formats");
	});

	QUnit.test("Api.Save sets the flag that is read after the macro", function (assert)
	{
		Asc.editor.SaveAfterMacros = false;
		AscBuilder.Word.Api.Save();
		assert.strictEqual(Asc.editor.SaveAfterMacros, true);
		Asc.editor.SaveAfterMacros = false;
	});

	QUnit.test("Shift+Cmd+Z is a redo shortcut on macOS", function (assert)
	{
		const redo = Asc.c_oAscDefaultShortcuts[Asc.c_oAscDocumentShortcutType.EditRedo];
		const keys = redo.map(function (shortcut)
		{
			return [shortcut.asc_GetKeyCode(), shortcut.asc_IsCtrl(), shortcut.asc_IsShift(), shortcut.asc_IsAlt(), shortcut.asc_IsCommand()].join();
		});
		assert.ok(keys.includes("90,false,true,false,true"), "Shift+Cmd+Z");
		assert.ok(keys.includes("89,false,false,false,true"), "Cmd+Y still works");
	});
});
