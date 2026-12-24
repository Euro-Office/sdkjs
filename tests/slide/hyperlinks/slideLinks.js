/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// A link to a slide is stored as the target's position ("ppaction://hlinksldjumpslide<N>")
// and saved to PPTX as "slide<N+1>.xml". When slides are inserted, moved or deleted, the
// stored position must be rewritten so the link still opens the slide it was made for.

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const SLIDE_JUMP = "ppaction://hlinksldjumpslide";

	// The slide api aliases getLogicDocument to private_GetLogicDocument; the test editor
	// keeps the base stub, which returns null.
	editor.WordControl.m_oLogicDocument = logicDocument;
	editor.getLogicDocument = editor.private_GetLogicDocument;

	// Builds a presentation with the given slides and returns them in order.
	function MakeSlides(count)
	{
		while (logicDocument.Slides.length)
			logicDocument.removeSlide(0);

		for (let i = 0; i < count; ++i)
		{
			editor.WordControl.GoToPage(logicDocument.Slides.length - 1);
			logicDocument.addNextSlide(0);
		}
		editor.WordControl.Thumbnails.CalculatePlaces();
		AscCommon.History.Clear();
		return logicDocument.Slides.slice();
	}

	// "New slide" on the slide at the given position: the new slide goes right after it.
	function NewSlideAfter(position)
	{
		editor.WordControl.GoToPage(position);
		logicDocument.addNextSlide(0);
	}

	function AddRectangle(slide)
	{
		const track = new AscFormat.NewShapeTrack('rect', 0, 0, AscFormat.GetDefaultTheme(), null, null, null, 0);
		track.track({}, 40, 40);
		const shape = track.getShape(false, AscTest.DrawingDocument, null);
		shape.setBDeleted(false);
		shape.setParent(slide);
		slide.addToSpTreeToPos(slide.cSld.spTree.length, shape);
		return shape;
	}

	function LinkShape(slide, position)
	{
		const shape = AddRectangle(slide);
		const link = new AscFormat.CT_Hyperlink();
		link.id = SLIDE_JUMP + position;
		shape.getCNvProps().setHlinkClick(link);
		return shape;
	}

	function AddLinkToParagraph(paragraph, position)
	{
		const hyperlink = new AscCommonWord.ParaHyperlink();
		const run = new AscCommonWord.ParaRun(paragraph, false);
		run.AddText("link");
		hyperlink.AddToContent(0, run);
		paragraph.AddToContent(0, hyperlink);
		hyperlink.SetValue(SLIDE_JUMP + position);
		return hyperlink;
	}

	function LinkText(slide, position)
	{
		const shape = AddRectangle(slide);
		if (!shape.getDocContent())
			shape.createTextBody();
		return AddLinkToParagraph(shape.getDocContent().Content[0], position);
	}

	function FindTextLinks(slide)
	{
		const links = [];
		slide.cSld.spTree.forEach(function (drawing)
		{
			const content = drawing.getDocContent && drawing.getDocContent();
			if (!content)
				return;
			content.GetAllParagraphs(undefined, []).forEach(function (paragraph)
			{
				paragraph.Content.forEach(function (item)
				{
					if (item instanceof AscCommonWord.ParaHyperlink)
						links.push(item);
				});
			});
		});
		return links;
	}

	// What the PPTX writer stores for a shape link.
	function SavedTarget(shape)
	{
		const writer = new AscCommon.CBinaryFileWriter();
		let target = null;
		writer._WriteString2 = function (type, value)
		{
			if (type === 0)
				target = value;
		};
		writer.Write_Hyperlink2(shape.getCNvProps().hlinkClick);
		return target;
	}

	QUnit.module("Links to slides follow their target slide", {
		beforeEach : function ()
		{
			AscCommon.History.Clear();
		}
	});

	QUnit.test("Shape link after a slide is inserted before the target", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);

		NewSlideAfter(1);

		assert.strictEqual(logicDocument.Slides.indexOf(slides[2]), 3, "The target is now at position 3");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "The link points to position 3");
		assert.strictEqual(SavedTarget(shape), "slide4.xml", "The saved file links to slide4.xml");
	});

	QUnit.test("Text link after a slide is inserted before the target", function (assert)
	{
		const slides = MakeSlides(3);
		const hyperlink = LinkText(slides[0], 2);

		NewSlideAfter(1);

		assert.strictEqual(hyperlink.GetValue(), SLIDE_JUMP + "3", "The link points to position 3");

		const props = [];
		const syncProps = editor.sync_HyperlinkPropCallback;
		editor.sync_HyperlinkPropCallback = function (hyperProps) {props.push(hyperProps);};
		try
		{
			hyperlink.Document_UpdateInterfaceState();
		}
		finally
		{
			editor.sync_HyperlinkPropCallback = syncProps;
		}
		assert.strictEqual(props[0] && props[0].get_Value(), SLIDE_JUMP + "3", "The link dialog shows position 3");
		assert.strictEqual(hyperlink.Copy(false, {}).GetValue(), SLIDE_JUMP + "3", "A copy points to position 3");
	});

	QUnit.test("Links before the target and to other slides", function (assert)
	{
		const slides = MakeSlides(4);
		const toFirst = LinkShape(slides[3], 0);
		const toLast = LinkShape(slides[0], 3);
		const toSecond = LinkShape(slides[2], 1);

		NewSlideAfter(1);

		assert.strictEqual(toFirst.getCNvProps().hlinkClick.id, SLIDE_JUMP + "0", "A link to a slide before the insertion is unchanged");
		assert.strictEqual(toSecond.getCNvProps().hlinkClick.id, SLIDE_JUMP + "1", "A link to the slide the new one follows is unchanged");
		assert.strictEqual(toLast.getCNvProps().hlinkClick.id, SLIDE_JUMP + "4", "A link to a slide after the insertion moves on by one");
	});

	QUnit.test("Moving the target slide", function (assert)
	{
		const slides = MakeSlides(4);
		const shape = LinkShape(slides[0], 3);

		logicDocument.shiftSlides(1, [3]);

		assert.strictEqual(logicDocument.Slides.indexOf(slides[3]), 1, "The target is now at position 1");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "1", "The link points to position 1");
	});

	QUnit.test("Deleting a slide before the target", function (assert)
	{
		const slides = MakeSlides(4);
		const shape = LinkShape(slides[0], 3);

		logicDocument.deleteSlides([slides[1]]);

		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "The link points to position 2");
	});

	QUnit.test("A link to a deleted slide keeps its number", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);

		logicDocument.deleteSlides([slides[2]]);

		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "The value is unchanged");
	});

	QUnit.test("Undo restores the slide and the link", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);
		AscCommon.History.Clear();

		NewSlideAfter(1);
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "After the insertion: position 3");

		logicDocument.Document_Undo();
		assert.strictEqual(logicDocument.Slides.length, 3, "The new slide is gone");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "After undo: position 2");

		logicDocument.Document_Redo();
		assert.strictEqual(logicDocument.Slides.length, 4, "Redo brings the slide back");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "After redo: position 3");
	});

	QUnit.test("Duplicating a slide that holds a link", function (assert)
	{
		const slides = MakeSlides(3);
		LinkText(slides[0], 2);

		logicDocument.shiftSlides(1, [0], true);

		const copy = logicDocument.Slides[1];
		assert.notStrictEqual(copy, slides[0], "A copy was inserted at position 1");
		assert.deepEqual(FindTextLinks(slides[0]).map(function (h) {return h.GetValue();}), [SLIDE_JUMP + "3"], "The original link points to position 3");
		assert.deepEqual(FindTextLinks(copy).map(function (h) {return h.GetValue();}), [SLIDE_JUMP + "3"], "The copied link points to position 3");
	});

	QUnit.test("Links in every cell of a table", function (assert)
	{
		const slides = MakeSlides(3);
		editor.WordControl.GoToPage(0);
		logicDocument.Add_FlowTable(2, 2);
		const frame = slides[0].cSld.spTree.find(function (drawing)
		{
			return drawing.getObjectType() === AscDFH.historyitem_type_GraphicFrame;
		});
		const table = frame.graphicObject;
		const inFirstCell = AddLinkToParagraph(table.Content[0].Get_Cell(0).Content.Content[0], 2);
		const inLastCell = AddLinkToParagraph(table.Content[1].Get_Cell(1).Content.Content[0], 2);
		table.CurCell = table.Content[0].Get_Cell(0);
		table.Selection.Use = false;

		NewSlideAfter(1);

		assert.strictEqual(inFirstCell.GetValue(), SLIDE_JUMP + "3", "Link in the cell with the cursor");
		assert.strictEqual(inLastCell.GetValue(), SLIDE_JUMP + "3", "Link in another cell");
	});

	QUnit.test("Links on a layout and on a master", function (assert)
	{
		const slides = MakeSlides(3);
		const master = logicDocument.slideMasters[0];
		const onLayout = LinkShape(master.sldLayoutLst[0], 2);
		const onMaster = LinkShape(master, 2);

		NewSlideAfter(1);

		assert.strictEqual(logicDocument.Slides.indexOf(slides[2]), 3, "The target is now at position 3");
		assert.strictEqual(onLayout.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "The layout link points to position 3");
		assert.strictEqual(onMaster.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "The master link points to position 3");

		master.sldLayoutLst[0].cSld.spTree.splice(master.sldLayoutLst[0].cSld.spTree.indexOf(onLayout), 1);
		master.cSld.spTree.splice(master.cSld.spTree.indexOf(onMaster), 1);
	});

	QUnit.test("A drawing locked by another user is left alone", function (assert)
	{
		const slides = MakeSlides(3);
		const locked = LinkShape(slides[0], 2);
		const free = LinkShape(slides[1], 2);
		locked.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeOther, false);

		try
		{
			NewSlideAfter(1);
		}
		finally
		{
			locked.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeNone, false);
		}

		assert.strictEqual(locked.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "The locked drawing is not written to");
		assert.strictEqual(free.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "Other drawings are renumbered");
	});

	QUnit.test("Slide changes outside the history are not renumbered", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);
		const extra = slides[1].createDuplicate();

		AscCommon.History.TurnOff();
		try
		{
			logicDocument.insertSlide(1, extra);
		}
		finally
		{
			AscCommon.History.TurnOn();
		}
		logicDocument.StartAction(AscDFH.historydescription_Presentation_AddNextSlide);
		logicDocument.FinalizeAction();

		assert.notOk(logicDocument.slideOrderBeforeChange, "No order was noted with the history off");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "The link is unchanged");

		// A file is read into a history without any point yet.
		AscCommon.History.Clear();
		logicDocument.insertSlide(1, slides[1].createDuplicate());
		assert.notOk(logicDocument.slideOrderBeforeChange, "No order was noted without a history point");
	});

	QUnit.test("A slide change is not renumbered in a later history point", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);

		// A builder call that inserts a slide but never recalculates in its own action.
		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Presentation_AddNextSlide);
		logicDocument.insertSlide(1, slides[1].createDuplicate());
		logicDocument.StartAction(AscDFH.historydescription_Presentation_AddNextSlide);
		logicDocument.FinalizeAction();

		assert.notOk(logicDocument.slideOrderBeforeChange, "The noted order was dropped");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "2", "Nothing was written into the later point");
	});

	QUnit.test("A stale order does not block the next slide change", function (assert)
	{
		const slides = MakeSlides(3);
		const shape = LinkShape(slides[0], 2);

		// A builder call that adds a slide at the end and never recalculates in its own point.
		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Presentation_AddNextSlide);
		logicDocument.insertSlide(3, slides[1].createDuplicate());

		// The next edit inserts a slide before the target.
		NewSlideAfter(1);

		assert.strictEqual(logicDocument.Slides.indexOf(slides[2]), 3, "The target is now at position 3");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, SLIDE_JUMP + "3", "The link follows the target");
		assert.notOk(logicDocument.slideOrderBeforeChange, "The noted order was used up");
	});

	QUnit.test("Reading the position from a link value", function (assert)
	{
		const read = AscCommonSlide.GetSlideJumpPosition;
		assert.strictEqual(read(SLIDE_JUMP + "0"), 0, "Position 0");
		assert.strictEqual(read(SLIDE_JUMP + "12"), 12, "Position 12");
		assert.strictEqual(read(SLIDE_JUMP), null, "No number");
		assert.strictEqual(read(SLIDE_JUMP + "2x"), null, "Not a number");
		assert.strictEqual(read("ppaction://hlinkshowjump?jump=nextslide"), null, "Another action");
		assert.strictEqual(read("https://example.com"), null, "An external link");
		assert.strictEqual(read(null), null, "No value");
	});

	// A link can sit on a text box itself or on a part of its text. With the cursor in the
	// text, "Edit link" and "Remove link" act on the text's link when the cursor or selection
	// is in one, and on the text box's link otherwise.
	let savedEditorId;
	QUnit.module("Edit and remove a link with the cursor in a text box", {
		beforeEach : function ()
		{
			AscCommon.History.Clear();
			// The test editor has no id; the text box's link is only handled in the editors
			// that support it.
			savedEditorId = editor.editorId;
			editor.editorId = AscCommon.c_oEditorId.Presentation;
		},
		afterEach : function ()
		{
			editor.editorId = savedEditorId;
		}
	});

	const BOX_LINK = "https://example.com/box";

	function TextBoxWithLink(slide, text)
	{
		const shape = AddRectangle(slide);
		if (!shape.getDocContent())
			shape.createTextBody();
		const run = new AscCommonWord.ParaRun(shape.getDocContent().Content[0], false);
		run.AddText(text);
		shape.getDocContent().Content[0].AddToContent(0, run);
		const link = new AscFormat.CT_Hyperlink();
		link.id = BOX_LINK;
		shape.getCNvProps().setHlinkClick(link);
		return shape;
	}

	function PutCursorAtStart(slide, shape)
	{
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(shape, 0);
		const content = shape.getDocContent();
		content.SetThisElementCurrent();
		content.RemoveSelection();
		content.CurPos.ContentPos = 0;
		content.Content[0].MoveCursorToStartPos(false);
		return content;
	}

	function LinkProps(value)
	{
		const props = new Asc.CHyperlinkProperty();
		props.put_Value(value);
		return props;
	}

	QUnit.test("The text box's link, with the cursor in text without a link", function (assert)
	{
		const slide = MakeSlides(1)[0];
		const shape = TextBoxWithLink(slide, "text");

		PutCursorAtStart(slide, shape);
		logicDocument.ModifyHyperlink(LinkProps("https://example.com/new"));
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, "https://example.com/new", "Edit changes the text box's link");

		PutCursorAtStart(slide, shape);
		logicDocument.RemoveHyperlink();
		assert.notOk(shape.getCNvProps().hlinkClick, "Remove takes the text box's link away");
	});

	QUnit.test("A link in the text, with the cursor in it", function (assert)
	{
		const slide = MakeSlides(1)[0];
		const shape = TextBoxWithLink(slide, " tail");
		const hyperlink = AddLinkToParagraph(shape.getDocContent().Content[0], 0);

		PutCursorAtStart(slide, shape);
		logicDocument.ModifyHyperlink(LinkProps("https://example.com/text"));
		assert.strictEqual(hyperlink.GetValue(), "https://example.com/text", "Edit changes the text's link");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, BOX_LINK, "The text box's link is unchanged");

		PutCursorAtStart(slide, shape);
		logicDocument.RemoveHyperlink();
		assert.strictEqual(FindTextLinks(slide).length, 0, "Remove takes the text's link away");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, BOX_LINK, "The text box's link stays");
	});

	QUnit.test("A link in the text, with a selection that runs past its end", function (assert)
	{
		const slide = MakeSlides(1)[0];
		const shape = TextBoxWithLink(slide, " tail");
		const hyperlink = AddLinkToParagraph(shape.getDocContent().Content[0], 0);

		PutCursorAtStart(slide, shape).SelectAll();
		logicDocument.ModifyHyperlink(LinkProps("https://example.com/text"));
		assert.strictEqual(hyperlink.GetValue(), "https://example.com/text", "Edit changes the text's link");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, BOX_LINK, "The text box's link is unchanged");

		PutCursorAtStart(slide, shape).SelectAll();
		logicDocument.RemoveHyperlink();
		assert.strictEqual(FindTextLinks(slide).length, 0, "Remove takes the text's link away");
		assert.strictEqual(shape.getCNvProps().hlinkClick.id, BOX_LINK, "The text box's link stays");
	});
});
