/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	let logicDocument = AscTest.CreateLogicDocument();
	const mode = Asc.c_oAscDisplayModeInReview;

	function createRun(text, reviewType)
	{
		let run = AscTest.CreateRun();
		run.AddText(text);
		if (undefined !== reviewType)
		{
			let info = new AscWord.ReviewInfo();
			info.UserName = "Anna";
			info.UserId   = "anna";
			info.DateTime = 1000;
			run.SetReviewTypeWithInfo(reviewType, info);
		}
		return run;
	}

	// "Keep" + deleted "DEL" + inserted "Ins" + "End", and a reference paragraph with the final text
	function setup()
	{
		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		AscTest.SetTrackRevisions(false);
		AscTest.ClearDocument();

		let paragraph = AscTest.CreateParagraph();
		paragraph.AddToContentToEnd(createRun("Keep"));
		paragraph.AddToContentToEnd(createRun("DEL", reviewtype_Remove));
		paragraph.AddToContentToEnd(createRun("Ins", reviewtype_Add));
		paragraph.AddToContentToEnd(createRun("End"));
		logicDocument.PushToContent(paragraph);

		let reference = AscTest.CreateParagraph();
		reference.AddToContentToEnd(createRun("KeepInsEnd"));
		logicDocument.PushToContent(reference);

		AscTest.Recalculate();
		return {paragraph : paragraph, reference : reference};
	}

	function lineWidth(paragraph)
	{
		return paragraph.Lines[0].Ranges[0].W;
	}

	// run index and position of the cursor in the paragraph
	function cursor(paragraph)
	{
		let runPos = paragraph.CurPos.ContentPos;
		return [runPos, paragraph.Content[runPos].State.ContentPos];
	}

	QUnit.module("Editable final view");

	QUnit.test("The mode is an editing mode with simple markup", function (assert)
	{
		setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.strictEqual(logicDocument.GetDisplayModeInReview(), mode.FinalEditable, "mode is set");
		assert.ok(logicDocument.IsHideMarkupInReview(), "markup is hidden");
		assert.ok(logicDocument.IsSimpleMarkupInReview(), "no hover balloons, as with simple markup");
		assert.notOk(logicDocument.IsViewModeInReview(), "not the read-only Final view");
		assert.notOk(AscCommon.CollaborativeEditing.Get_GlobalLock(), "the document is not locked");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		assert.notOk(logicDocument.IsHideMarkupInReview(), "markup is shown again");
	});

	QUnit.test("Deleted text takes no space, the changes stay in the document", function (assert)
	{
		let s = setup();
		let fullWidth = lineWidth(s.paragraph);
		assert.ok(fullWidth > lineWidth(s.reference), "with markup the deleted text takes space");

		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.strictEqual(lineWidth(s.paragraph), lineWidth(s.reference), "the line is as wide as the final text");
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Keep"], [reviewtype_Remove, "DEL"], [reviewtype_Add, "Ins"], [reviewtype_Common, "End"]],
			"the tracked changes are unchanged");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		assert.strictEqual(lineWidth(s.paragraph), fullWidth, "back in markup view the deleted text takes space again");
	});

	QUnit.test("The cursor steps over hidden deleted text", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);

		AscTest.MoveCursorToParagraph(s.paragraph, true);
		AscTest.MoveCursorRight(false, false, 4);
		assert.deepEqual(cursor(s.paragraph).slice(0, 1), [0], "after 'Keep'");

		AscTest.MoveCursorRight();
		assert.deepEqual(cursor(s.paragraph), [2, 1], "one step right lands after 'I', not inside 'DEL'");

		AscTest.MoveCursorLeft();
		AscTest.MoveCursorLeft();
		assert.deepEqual(cursor(s.paragraph), [0, 3], "two steps left land between 'Kee' and 'p'");
	});

	// cursor directly after the hidden "DEL", at the start of "Ins"
	function cursorAfterHidden(paragraph)
	{
		AscTest.MoveCursorToParagraph(paragraph, true);
		AscTest.MoveCursorRight(false, false, 5);
		AscTest.MoveCursorLeft();
	}

	function backspace()
	{
		logicDocument.Remove(-1, false, false, false);
	}

	QUnit.test("Backspace after hidden deleted text acts on the visible character before it", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);

		AscTest.SetTrackRevisions(true);
		cursorAfterHidden(s.paragraph);
		backspace();
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Kee"], [reviewtype_Remove, "pDEL"], [reviewtype_Add, "Ins"], [reviewtype_Common, "End"]],
			"with track changes, 'p' is marked as deleted at the first press");

		s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(false);
		cursorAfterHidden(s.paragraph);
		backspace();
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Kee"], [reviewtype_Remove, "DEL"], [reviewtype_Add, "Ins"], [reviewtype_Common, "End"]],
			"without track changes, 'p' is removed and the hidden deleted text stays");
	});

	QUnit.test("Delete before hidden deleted text acts on the visible character after it", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(false);

		AscTest.MoveCursorToParagraph(s.paragraph, true);
		AscTest.MoveCursorRight(false, false, 4);
		logicDocument.Remove(1, false, false, false);
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Keep"], [reviewtype_Remove, "DEL"], [reviewtype_Add, "ns"], [reviewtype_Common, "End"]],
			"'I' is removed, the hidden deleted text stays");
	});

	QUnit.test("Typing is tracked as before", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(true);

		AscTest.MoveCursorToParagraph(s.paragraph, false);
		AscTest.EnterText("X");
		let review = AscTest.GetParagraphReviewText(s.paragraph);
		assert.deepEqual(review[review.length - 1], [reviewtype_Add, "X"], "the new text is an insertion");
		assert.deepEqual(review[1], [reviewtype_Remove, "DEL"], "the deleted text is still there");

		AscTest.SetTrackRevisions(false);
	});
});
