/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const builderApi = AscBuilder.Slide.Api;
	if (AscBuilder.Slide.init)
		AscBuilder.Slide.init();
	AscFormat.CHART_STYLE_MANAGER.init();

	function AddSlide()
	{
		const slideIndex = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(0);
		editor.WordControl.Thumbnails.CalculatePlaces();
		logicDocument.Set_CurPage(slideIndex);
		return logicDocument.Slides[slideIndex];
	}

	function AddTextShape(slide, sText)
	{
		const apiSlide = builderApi.GetPresentation().GetSlideByIndex(slide.num);
		const fill = builderApi.CreateSolidFill(builderApi.CreateRGBColor(200, 200, 200));
		const stroke = builderApi.CreateStroke(0, builderApi.CreateNoFill());
		const apiShape = builderApi.CreateShape("rect", 300 * 36000, 150 * 36000, fill, stroke);
		apiSlide.AddObject(apiShape);
		const apiContent = apiShape.GetDocContent();
		apiContent.RemoveAllElements();
		const apiParagraph = builderApi.CreateParagraph();
		apiParagraph.AddText(sText);
		apiContent.Push(apiParagraph);
		apiContent.RemoveElement(0);
		return apiShape.Shape;
	}

	function PutCursorAtStart(slide, shape)
	{
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(shape, 0);
		const docContent = shape.getDocContent();
		docContent.SetThisElementCurrent();
		docContent.RemoveSelection();
		docContent.CurPos.ContentPos = 0;
		docContent.Content[0].MoveCursorToStartPos(false);
		return docContent.Content[0];
	}

	function PutCursorAtEnd(slide, shape)
	{
		const paragraph = PutCursorAtStart(slide, shape);
		paragraph.MoveCursorToEndPos(false);
		return paragraph;
	}

	// Like CTextInput.addTextCodes: enter the text again when the correction is refused
	function TypeAndCorrect(paragraph)
	{
		logicDocument.EnterText("ab");
		const isCorrected = logicDocument.CorrectEnterText("b", "x");
		if (true !== isCorrected)
			logicDocument.EnterText("x");
		return {isCorrected : isCorrected, text : AscTest.GetParagraphText(paragraph)};
	}

	QUnit.module("Presentation editor fixes");

	QUnit.test("Text input corrections in shape text", function (assert)
	{
		let slide = AddSlide();
		let result = TypeAndCorrect(PutCursorAtEnd(slide, AddTextShape(slide, "q")));
		assert.deepEqual(result, {isCorrected : true, text : "qax"}, "Correction in left-to-right text");

		slide = AddSlide();
		const paragraph = PutCursorAtEnd(slide, AddTextShape(slide, "q"));
		paragraph.SetParagraphBidi(true);
		result = TypeAndCorrect(paragraph);
		assert.deepEqual(result, {isCorrected : true, text : "qax"}, "Correction in right-to-left text");
	});

	QUnit.test("Arrow keys follow the visual direction in right-to-left shape text", function (assert)
	{
		const slide = AddSlide();
		const shape = AddTextShape(slide, "abc");

		let paragraph = PutCursorAtStart(slide, shape);
		logicDocument.MoveCursorRight(false, false);
		assert.ok(!paragraph.IsCursorAtBegin(), "Right moves forward in left-to-right text");

		paragraph = PutCursorAtStart(slide, shape);
		paragraph.SetParagraphBidi(true);
		logicDocument.MoveCursorLeft(false, false);
		assert.ok(!paragraph.IsCursorAtBegin(), "Left moves forward in right-to-left text");

		paragraph = PutCursorAtEnd(slide, shape);
		logicDocument.MoveCursorRight(false, false);
		assert.ok(!paragraph.IsCursorAtEnd(), "Right moves back in right-to-left text");
	});

	QUnit.test("Switching a shape paragraph to right-to-left mirrors its alignment", function (assert)
	{
		const slide = AddSlide();
		const paragraph = PutCursorAtStart(slide, AddTextShape(slide, "abc"));
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Left, "A new paragraph is left-aligned");

		paragraph.SetParagraphBidi(true);
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Right, "Right-to-left aligns it right");

		paragraph.SetParagraphBidi(false);
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Left, "Back to left-to-right aligns it left");
	});

	QUnit.test("Table borders set to none get no fill", function (assert)
	{
		AddSlide();
		const black = new Asc.asc_CColor(0, 0, 0);
		const borders = {
			Left : {Value : AscWord.BorderType.none, Color : black},
			Top  : {Value : AscWord.BorderType.single, Color : black}
		};
		Asc.asc_docs_api.prototype.tblApply.call(editor, {CellBorders : borders});
		assert.ok(borders.Left.Unifill.isNoFill(), "Border set to none has no fill");
		assert.notOk(borders.Top.Unifill.isNoFill(), "Single border keeps its color");
	});

	QUnit.test("GetSlide returns the same slide as GetSlideByIndex", function (assert)
	{
		const slide = AddSlide();
		const presentation = builderApi.GetPresentation();
		assert.ok(presentation.GetSlide(slide.num), "GetSlide returns a slide");
		assert.strictEqual(presentation.GetSlide(slide.num).Slide, presentation.GetSlideByIndex(slide.num).Slide, "Both return the same slide");
	});

	function AddChartWithTitles(slide)
	{
		const apiSlide = builderApi.GetPresentation().GetSlideByIndex(slide.num);
		const apiChart = builderApi.CreateChart("bar", [[200, 240], [250, 260]], ["A", "B"], ["2014", "2015"], 4051300, 2347595, 24);
		apiChart.SetTitle("Title", 13);
		apiChart.SetHorAxisTitle("Axis", 10);
		apiSlide.AddObject(apiChart);
		// As in the editor: the recalculation links each title to its chart
		apiChart.Chart.recalculate();
		return apiChart.Chart;
	}

	// Like a click into the title text (DrawingObjectsHandlers): the chart and the title are selected
	function PutCursorInChartTitle(slide, chartSpace, title)
	{
		const controller = slide.graphicObjects;
		controller.resetSelection();
		controller.selectObject(chartSpace, 0);
		controller.selection.chartSelection = chartSpace;
		chartSpace.selectTitle(title, 0);
		chartSpace.selection.textSelection = title;
		title.getDocContent().MoveCursorToEndPos(false);
	}

	function GetTitleText(title)
	{
		return AscTest.GetParagraphText(title.getDocContent().Content[0]);
	}

	function PasteText(assert, text, onPasted)
	{
		const done = assert.async();
		AscCommon.PasteElementsId.g_bIsDocumentCopyPaste = false;
		let isPasted = false;
		editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, text, undefined, undefined, undefined, function ()
		{
			isPasted = true;
		});
		setTimeout(function ()
		{
			assert.ok(isPasted, "Paste finished");
			onPasted();
			done();
		}, 100);
	}

	QUnit.test("Paste into a chart title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.title;
		PutCursorInChartTitle(slide, chartSpace, title);
		PasteText(assert, "P", function ()
		{
			assert.strictEqual(GetTitleText(title), "TitleP", "Text is pasted at the cursor");
		});
	});

	QUnit.test("Paste into a chart axis title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.plotArea.axId.find(function (axis) {return !!axis.title;}).title;
		PutCursorInChartTitle(slide, chartSpace, title);
		PasteText(assert, "P", function ()
		{
			assert.strictEqual(GetTitleText(title), "AxisP", "Text is pasted at the cursor");
		});
	});

	QUnit.test("Copy from a chart title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.title;
		PutCursorInChartTitle(slide, chartSpace, title);
		title.getDocContent().SelectAll();
		const content = logicDocument.GetSelectedContent2();
		assert.ok(content, "Selected content is returned");
	});

	QUnit.test("ReplaceTextSmart in shape text", function (assert)
	{
		const slide = AddSlide();
		const docContent = PutCursorAtStart(slide, AddTextShape(slide, "first")).GetParent();
		const editorId = Asc.editor.editorId;
		Asc.editor.editorId = AscCommon.c_oEditorId.Presentation;
		try
		{
			const apiParagraph = new AscBuilder.ApiParagraph(docContent.Content[0]);
			apiParagraph.InsertParagraph("last", "after");
			const getTexts = function() {return docContent.Content.map(AscTest.GetParagraphText);};

			assert.strictEqual(builderApi.ReplaceTextSmart(["x"]), false, "Nothing is selected");
			assert.deepEqual(getTexts(), ["first", "last"], "Text without a selection");

			docContent.Selection.Use = true;
			docContent.Selection.StartPos = 0;
			docContent.Selection.EndPos = 0;
			docContent.Content[0].SelectAll(1);

			logicDocument.StartAction(0);
			assert.strictEqual(builderApi.ReplaceTextSmart(["one", "two", "three"]), true, "Text is selected");
			logicDocument.FinalizeAction();
			assert.deepEqual(getTexts(), ["one", "two", "three", "last"], "More strings than selected paragraphs");

			AscCommon.History.Undo();
			assert.deepEqual(getTexts(), ["first", "last"], "One undo step");
		}
		finally
		{
			Asc.editor.editorId = editorId;
		}
	});

	QUnit.test("Builder paragraphs in shape text", function (assert)
	{
		const slide = AddSlide();
		const docContent = PutCursorAtStart(slide, AddTextShape(slide, "first")).GetParent();
		const apiParagraph = new AscBuilder.ApiParagraph(docContent.Content[0]);

		const inserted = apiParagraph.InsertParagraph("second", "after", true);
		assert.strictEqual(inserted.Paragraph.bFromDocument, false, "Inserted paragraph is a drawing paragraph");

		const restored = builderApi.FromJSON(apiParagraph.ToJSON());
		assert.strictEqual(restored.Paragraph.GetParent(), null, "Paragraph from JSON has no parent before it is added");
		assert.strictEqual(JSON.parse(restored.ToJSON())["type"], "paragraph", "Paragraph without a parent can be written");

		assert.strictEqual(apiParagraph.Delete(), true, "Delete");
		assert.deepEqual(docContent.Content.map(AscTest.GetParagraphText), ["second"], "Text after the deletion");
	});

	QUnit.test("ApplyTheme always returns a result", function (assert)
	{
		const api = Object.create(editor);
		["ChangeTheme", "EndLoadTheme", "pluginMethod_ApplyTheme", "pluginMethod_GetEditorThemes"].forEach(function (name)
		{
			api[name] = AscCommon.SlideEditorApi.prototype[name];
		});
		let isLocked = false;
		let isAsync = true;
		const applied = [];
		const results = [];
		api.asc_registerCallback = function () {};
		api.sync_EndAction = function () {};
		api.inkDrawer = {startSilentMode : function () {}, endSilentMode : function () {}};
		api.WordControl = {
			ThemeGenerateThumbnails : function () {},
			CheckLayouts : function () {},
			m_oLogicDocument : {
				Document_Is_SelectionLocked : function () {return isLocked;},
				StartAction : function () {},
				FinalizeAction : function () {},
				GetSelectedSlides : function () {return [];},
				changeTheme : function (theme) {applied.push(theme.Index);}
			}
		};
		const themes = ["Blank", "Office"].map(function (name, index)
		{
			return {Index : index, get_Name : function () {return name;}};
		});
		api.ThemeLoader = {
			Themes : {EditorThemes : themes},
			StartLoadTheme : function (index)
			{
				if (isAsync)
					this.loading = themes[index];
				else
					api.EndLoadTheme(themes[index]);
			}
		};

		const oldManager = window.g_asc_plugins;
		window.g_asc_plugins = undefined;
		const manager = Asc.createPluginsManager(api);
		function applyTheme(theme)
		{
			manager.internalCallbacks.push(function (result) {results.push(result);});
			manager.callMethod(manager.internalGuid, "ApplyTheme", [theme]);
		}

		assert.deepEqual(api["pluginMethod_GetEditorThemes"](), [{"index" : 0, "name" : "Blank"}, {"index" : 1, "name" : "Office"}]);

		[2, -1, 0.5, NaN, null, undefined, "", "unknown", {}].forEach(applyTheme);
		assert.deepEqual(results.splice(0), new Array(9).fill(false), "false for unknown themes");

		isLocked = true;
		applyTheme(1);
		isLocked = false;
		assert.deepEqual(results.splice(0), [false], "false when another user holds the lock");

		applyTheme("OFFICE");
		applyTheme(0);
		assert.deepEqual(results, [], "waits for the theme");
		api.EndLoadTheme(api.ThemeLoader.loading);
		assert.deepEqual(results, [true], "then returns true");
		api.EndLoadTheme(api.ThemeLoader.loading);
		assert.deepEqual(results.splice(0), [true, true], "so does the one that waited in the queue");
		assert.deepEqual(applied, [1, 0], "both themes are applied");

		isAsync = false;
		applyTheme(1);
		applyTheme(1);
		assert.deepEqual(results, [true, true], "a theme that is loaded already returns once");
		window.g_asc_plugins = oldManager;
	});

	// Keep last:the layout added here can't be recalculated by the test editor
	QUnit.test("Placeholders on a new slide follow the layout", function (assert)
	{
		const master = logicDocument.slideMasters[0];
		master.addTitleLayout();
		const layout = master.sldLayoutLst[master.sldLayoutLst.length - 1];
		assert.ok(layout.cSld.spTree.some(function (sp) {return sp.isPlaceholder() && sp.spPr.xfrm;}), "Layout placeholders have their own transform");

		// The action alone: the test editor can't recalculate thumbnails for a layout added at runtime
		const slidesBefore = logicDocument.Slides.slice();
		AscCommon.History.Create_NewPoint();
		logicDocument.addNextSlideAction(logicDocument.GetAllLayouts().indexOf(layout));
		const slide = logicDocument.Slides.find(function (slide) {return slidesBefore.indexOf(slide) === -1;});
		assert.strictEqual(slide.Layout, layout, "New slide uses the layout");
		const placeholders = slide.cSld.spTree.filter(function (sp) {return sp.isPlaceholder();});
		assert.ok(placeholders.length > 0, "New slide has placeholders");
		placeholders.forEach(function (sp)
		{
			assert.notOk(sp.spPr.xfrm, "Placeholder has no own transform");
			const levels = sp.txBody ? sp.txBody.lstStyle.levels.filter(function (level) {return !!level;}) : [];
			assert.strictEqual(levels.length, 0, "Placeholder has an empty list style");
		});
	});
});
