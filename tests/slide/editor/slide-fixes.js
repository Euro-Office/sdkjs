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

	function AddSlide()
	{
		const slideIndex = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(slideIndex);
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

	QUnit.module("Presentation editor fixes");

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
	});
});
