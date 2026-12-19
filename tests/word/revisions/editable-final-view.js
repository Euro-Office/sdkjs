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

	// "Before" / fully deleted paragraph (text and paragraph mark) / "After"
	function setupDeletedParagraph()
	{
		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		AscTest.SetTrackRevisions(false);
		AscTest.ClearDocument();

		let before = AscTest.CreateParagraph();
		before.AddToContentToEnd(createRun("Before"));
		logicDocument.PushToContent(before);

		let deleted = AscTest.CreateParagraph();
		deleted.AddToContentToEnd(createRun("Gone", reviewtype_Remove));
		let info = new AscWord.ReviewInfo();
		info.UserName = "Anna";
		info.UserId   = "anna";
		info.DateTime = 1000;
		deleted.SetReviewTypeWithInfo(reviewtype_Remove, info);
		logicDocument.PushToContent(deleted);

		let after = AscTest.CreateParagraph();
		after.AddToContentToEnd(createRun("After"));
		logicDocument.PushToContent(after);

		AscTest.Recalculate();
		return {before : before, deleted : deleted, after : after};
	}

	function paragraphHeight(paragraph)
	{
		let bounds = paragraph.GetPageBounds(0);
		return bounds.Bottom - bounds.Top;
	}

	QUnit.test("A fully deleted paragraph takes no space", function (assert)
	{
		let s = setupDeletedParagraph();
		let afterTop = s.after.GetPageBounds(0).Top;
		assert.ok(paragraphHeight(s.deleted) > 0, "with markup the deleted paragraph has a height");

		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.ok(s.deleted.IsHiddenInReview(), "the paragraph is hidden");
		assert.strictEqual(paragraphHeight(s.deleted), 0, "it takes no height");
		assert.strictEqual(s.after.GetPageBounds(0).Top, s.before.GetPageBounds(0).Bottom, "the next paragraph follows directly");
		assert.notOk(s.before.IsHiddenInReview(), "other paragraphs stay");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		assert.notOk(s.deleted.IsHiddenInReview(), "shown again with markup");
		assert.strictEqual(s.after.GetPageBounds(0).Top, afterTop, "the layout is as before");
	});

	QUnit.test("A paragraph with a deleted mark but visible text stays", function (assert)
	{
		let s = setupDeletedParagraph();
		s.deleted.AddToContentToEnd(createRun("Kept"));
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.notOk(s.deleted.IsHiddenInReview(), "visible text keeps the paragraph");
	});

	QUnit.test("The cursor steps over a hidden paragraph", function (assert)
	{
		let s = setupDeletedParagraph();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);

		AscTest.MoveCursorToParagraph(s.before, false);
		AscTest.MoveCursorRight();
		assert.strictEqual(logicDocument.GetCurrentParagraph(true), s.after, "right from the end of 'Before' goes to 'After'");
		assert.strictEqual(s.after.IsCursorAtBegin(), true, "at its start");

		AscTest.MoveCursorLeft();
		assert.strictEqual(logicDocument.GetCurrentParagraph(true), s.before, "left goes back to 'Before'");

		AscTest.MoveCursorToParagraph(s.before, false);
		logicDocument.MoveCursorDown(false, false);
		assert.strictEqual(logicDocument.GetCurrentParagraph(true), s.after, "down from 'Before' goes to 'After'");

		logicDocument.MoveCursorUp(false, false);
		assert.strictEqual(logicDocument.GetCurrentParagraph(true), s.before, "up from 'After' goes to 'Before'");
	});

	// Numbered list "One" / fully deleted "Two" / "Three"
	function setupNumberedList()
	{
		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		AscTest.SetTrackRevisions(false);
		AscTest.ClearDocument();

		let numberingManager = logicDocument.GetNumberingManager();
		let num = numberingManager.CreateNum();
		AscWord.GetNumberingObjectByDeprecatedTypes(2, 7).FillNum(num);
		numberingManager.AddNum(num);

		let items = [];
		["One", "Two", "Three"].forEach(function(text, index)
		{
			let paragraph = AscTest.CreateParagraph();
			paragraph.AddToContentToEnd(createRun(text, 1 === index ? reviewtype_Remove : undefined));
			paragraph.SetNumPr(num.GetId(), 0);
			if (1 === index)
			{
				let info = new AscWord.ReviewInfo();
				info.UserName = "Anna";
				info.UserId   = "anna";
				info.DateTime = 1000;
				paragraph.SetReviewTypeWithInfo(reviewtype_Remove, info);
			}
			logicDocument.PushToContent(paragraph);
			items.push(paragraph);
		});

		AscTest.Recalculate();
		return items;
	}

	QUnit.test("A deleted list item is not counted, old numbers are not shown", function (assert)
	{
		let items = setupNumberedList();
		let third = items[2].Numbering.Internal;
		assert.strictEqual(third.FinalCalcValue, 2, "with markup the third item is number 2 in the final text");
		assert.strictEqual(third.SourceCalcValue, 3, "and shows the old number 3 struck out");

		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		third = items[2].Numbering.Internal;
		assert.strictEqual(third.FinalCalcValue, 2, "the third item shows number 2");
		assert.strictEqual(third.SourceNumInfo, undefined, "no old number next to it");
		assert.strictEqual(items[1].Numbering.WidthNum, 0, "the deleted item shows no number");
		assert.strictEqual(items[0].Numbering.Internal.FinalCalcValue, 1, "the first item stays number 1");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		assert.strictEqual(items[2].Numbering.Internal.SourceCalcValue, 3, "with markup the old number is back");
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

	// paragraphs of the document: "H" for a hidden one, "*" for the one with the cursor, the review type of the mark
	// and the review text
	function documentState()
	{
		let current = logicDocument.GetCurrentParagraph(true);
		return logicDocument.Content.map(function(paragraph)
		{
			return (paragraph === current ? "*" : "") + (paragraph.IsHiddenInReview() ? "H" : "")
				+ paragraph.GetReviewType() + JSON.stringify(AscTest.GetParagraphReviewText(paragraph));
		}).join(" | ");
	}

	function finalEditableDeletedParagraph(isTrack)
	{
		let s = setupDeletedParagraph();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(isTrack);
		return s;
	}

	QUnit.test("Backspace after a hidden paragraph acts on the paragraph mark before it", function (assert)
	{
		[true, false].forEach(function(isTrack)
		{
			let s = finalEditableDeletedParagraph(isTrack);
			let name = isTrack ? "with track changes: " : "without track changes: ";
			AscTest.MoveCursorToParagraph(s.after, true);
			backspace();
			assert.strictEqual(documentState(), '*1[[0,"Before"]] | H1[[1,"Gone"]] | 0[[0,"After"]]',
				name + "the mark of 'Before' is deleted as a tracked change, the hidden paragraph stays");
			assert.ok(s.before.IsCursorAtEnd(), name + "the cursor is at the end of 'Before', not in the hidden paragraph");

			AscTest.EnterText("X");
			assert.strictEqual(documentState(), isTrack
				? '*1[[0,"Before"],[2,"X"]] | H1[[1,"Gone"]] | 0[[0,"After"]]'
				: '*1[[0,"BeforeX"]] | H1[[1,"Gone"]] | 0[[0,"After"]]',
				name + "typed text goes after 'Before'");
		});
		AscTest.SetTrackRevisions(false);
	});

	QUnit.test("Delete before a hidden paragraph acts on the paragraph mark, the cursor skips the hidden paragraph", function (assert)
	{
		[true, false].forEach(function(isTrack)
		{
			let s = finalEditableDeletedParagraph(isTrack);
			let name = isTrack ? "with track changes: " : "without track changes: ";
			AscTest.MoveCursorToParagraph(s.before, false);
			logicDocument.Remove(1, false, false, false);
			assert.strictEqual(documentState(), '1[[0,"Before"]] | H1[[1,"Gone"]] | *0[[0,"After"]]',
				name + "the mark of 'Before' is deleted as a tracked change, the hidden paragraph stays");
			assert.ok(s.after.IsCursorAtBegin(), name + "the cursor is at the start of 'After'");

			AscTest.EnterText("X");
			assert.strictEqual(documentState(), isTrack
				? '1[[0,"Before"]] | H1[[1,"Gone"]] | *0[[2,"X"],[0,"After"]]'
				: '1[[0,"Before"]] | H1[[1,"Gone"]] | *0[[0,"XAfter"]]',
				name + "typed text goes before 'After'");
		});
		AscTest.SetTrackRevisions(false);
	});

	QUnit.test("Removing a selection across a hidden paragraph keeps the hidden text", function (assert)
	{
		let s = finalEditableDeletedParagraph(false);
		AscTest.MoveCursorToParagraph(s.before, false);
		logicDocument.MoveCursorDown(true, false);
		assert.strictEqual(logicDocument.GetCurrentParagraph(true), s.after, "Shift+Down ends in 'After', not in the hidden paragraph");

		logicDocument.Remove(1, false, false, false);
		assert.strictEqual(documentState(), '*1[[0,"Before"]] | H1[[1,"Gone"]] | 0[[1,"After"]]',
			"without track changes the selection is removed as a tracked change, the hidden paragraph stays");
		assert.notOk(logicDocument.IsTrackRevisions(), "track changes are still off");
	});

	QUnit.test("Removing a selection with hidden deleted text keeps the hidden text", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(false);

		// select "p" + hidden "DEL" + "I"
		AscTest.MoveCursorToParagraph(s.paragraph, true);
		AscTest.MoveCursorRight(false, false, 3);
		AscTest.MoveCursorRight(true, false, 2);
		logicDocument.Remove(1, false, false, false);
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Kee"], [reviewtype_Remove, "pDEL"], [reviewtype_Add, "ns"], [reviewtype_Common, "End"]],
			"'p' is marked as deleted, the inserted 'I' is removed (as with track changes), the hidden 'DEL' stays");
		assert.strictEqual(lineWidth(s.paragraph) < lineWidth(s.reference), true, "the removed text is gone from the view");

		s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.SetTrackRevisions(false);
		AscTest.MoveCursorToParagraph(s.paragraph, false);
		AscTest.MoveCursorLeft(true, false, 3);
		logicDocument.Remove(1, false, false, false);
		assert.deepEqual(AscTest.GetParagraphReviewText(s.paragraph),
			[[reviewtype_Common, "Keep"], [reviewtype_Remove, "DEL"], [reviewtype_Add, "Ins"]],
			"a selection without hidden text is removed for real");
	});
	// the text of the paragraph with the cursor
	function where()
	{
		let paragraph = logicDocument.GetCurrentParagraph(true);
		return paragraph ? AscTest.GetParagraphText(paragraph) : null;
	}

	function createDeletedParagraph(text)
	{
		let paragraph = AscTest.CreateParagraph();
		paragraph.AddToContentToEnd(createRun(text, reviewtype_Remove));
		let info = new AscWord.ReviewInfo();
		info.UserName = "Anna";
		info.UserId   = "anna";
		info.DateTime = 1000;
		paragraph.SetReviewTypeWithInfo(reviewtype_Remove, info);
		return paragraph;
	}

	// optional "Before" / the given number of fully deleted paragraphs / "After"
	function setupHiddenParagraphs(count, withBefore)
	{
		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		AscTest.SetTrackRevisions(false);
		AscTest.ClearDocument();

		let before = null;
		if (withBefore)
		{
			before = AscTest.CreateParagraph();
			before.AddToContentToEnd(createRun("Before"));
			logicDocument.PushToContent(before);
		}

		let hidden = [];
		for (let index = 0; index < count; ++index)
		{
			let paragraph = createDeletedParagraph("Gone" + index);
			logicDocument.PushToContent(paragraph);
			hidden.push(paragraph);
		}

		let after = AscTest.CreateParagraph();
		after.AddToContentToEnd(createRun("After"));
		logicDocument.PushToContent(after);

		AscTest.Recalculate();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		return {before : before, hidden : hidden, after : after};
	}

	QUnit.test("The cursor steps over any number of hidden paragraphs", function (assert)
	{
		let s = setupHiddenParagraphs(150, true);

		AscTest.MoveCursorToParagraph(s.before, false);
		AscTest.MoveCursorRight();
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "right from 'Before' goes over 150 hidden paragraphs to 'After'");
		assert.ok(s.after.IsCursorAtBegin(), "at its start");

		AscTest.MoveCursorLeft();
		assert.strictEqual(where(), AscTest.GetParagraphText(s.before), "left goes back to 'Before'");
		assert.ok(s.before.IsCursorAtEnd(), "at its end");

		logicDocument.MoveCursorDown(false, false);
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "down goes to 'After'");

		AscTest.MoveCursorToParagraph(s.before, false);
		logicDocument.MoveCursorRight(true, false);
		logicDocument.MoveCursorRight(true, false);
		assert.strictEqual(AscTest.GetParagraphText(logicDocument.GetCurrentParagraph(false, null, {EndInSelection : true})), "After",
			"Shift+Right twice (the paragraph mark, then the next character) selects into 'After'");
	});

	QUnit.test("Hidden paragraphs at the start of the document do not trap the cursor", function (assert)
	{
		let s = setupHiddenParagraphs(3, false);
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "switching to the view moves the cursor out of a hidden paragraph");

		logicDocument.MoveCursorToStartOfDocument();
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "Ctrl+Home goes to the first visible paragraph");
		assert.ok(s.after.IsCursorAtBegin(), "at its start");

		logicDocument.MoveCursorUp(false, false);
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "Up stays in the first visible paragraph");

		AscTest.MoveCursorLeft();
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "Left stays in the first visible paragraph");

		logicDocument.MoveCursorToStartOfLine(false);
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "Home stays");

		let bounds = s.after.GetPageBounds(0);
		AscTest.ClickMouseButton(bounds.Left + 5, 0, 0);
		assert.strictEqual(where(), AscTest.GetParagraphText(s.after), "a click at the top of the page goes to the first visible paragraph");

		AscTest.EnterText("X");
		assert.strictEqual(AscTest.GetParagraphText(s.after).indexOf("X") !== -1, true, "typing lands in the visible text");
		assert.ok(s.hidden.every(function(paragraph) { return AscTest.GetParagraphText(paragraph).indexOf("X") === -1; }),
			"and not in a hidden paragraph");
	});

	QUnit.test("A hidden paragraph at the start of a table cell does not trap the cursor", function (assert)
	{
		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		AscTest.SetTrackRevisions(false);
		AscTest.ClearDocument();

		let before = AscTest.CreateParagraph();
		before.AddToContentToEnd(createRun("Before"));
		logicDocument.PushToContent(before);

		let table = AscTest.CreateTable(1, 1);
		let cellContent = table.GetRow(0).GetCell(0).GetContent();
		cellContent.AddToContent(0, createDeletedParagraph("Gone"));
		let cell = cellContent.Content[1];
		cell.AddToContentToEnd(createRun("Cell"));
		logicDocument.PushToContent(table);

		let after = AscTest.CreateParagraph();
		after.AddToContentToEnd(createRun("After"));
		logicDocument.PushToContent(after);
		AscTest.Recalculate();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.ok(cellContent.Content[0].IsHiddenInReview(), "the first paragraph of the cell is hidden");

		AscTest.MoveCursorToParagraph(before, false);
		AscTest.MoveCursorRight();
		assert.strictEqual(where(), AscTest.GetParagraphText(cell), "right from 'Before' goes into the visible text of the cell");

		AscTest.MoveCursorToParagraph(before, false);
		logicDocument.MoveCursorDown(false, false);
		assert.strictEqual(where(), AscTest.GetParagraphText(cell), "down from 'Before' too");
	});

	function search(text)
	{
		if (!logicDocument.Api.sync_SearchEndCallback)
			logicDocument.Api.sync_SearchEndCallback = function() {};

		let props = new AscCommon.CSearchSettings();
		props.SetText(text);
		return logicDocument.Search(props, false).Count;
	}

	QUnit.test("Find does not find hidden deleted text", function (assert)
	{
		let s = setup();
		assert.strictEqual(search("DEL"), 1, "with markup deleted text is found");

		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.strictEqual(search("DEL"), 0, "in the editable final view it is not found");
		assert.strictEqual(search("Keep"), 2, "visible text is found");

		setupDeletedParagraph();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		assert.strictEqual(search("Gone"), 0, "nor the text of a hidden paragraph");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		assert.strictEqual(search("Gone"), 1, "back with markup it is found again");
	});

	function copiedText()
	{
		let content = logicDocument.GetSelectedContent(false, {SkipHiddenInReview : true});
		return content.Elements.map(function(element)
		{
			return AscTest.GetParagraphText(element.Element);
		});
	}

	QUnit.test("Copy leaves out hidden deleted text", function (assert)
	{
		let s = setup();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		logicDocument.SelectAll();
		assert.deepEqual(copiedText(), ["KeepInsEnd", "KeepInsEnd"], "the copied text is the text you see");

		let d = setupDeletedParagraph();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		logicDocument.SelectAll();
		assert.deepEqual(copiedText(), ["Before", "After"], "a hidden paragraph is left out");

		logicDocument.SetDisplayModeInReview(mode.Edit, false);
		logicDocument.SelectAll();
		assert.deepEqual(copiedText(), ["Before", "Gone", "After"], "with markup everything is copied as before");
	});

	function selectedChange()
	{
		return logicDocument.GetSelectedText(false);
	}

	QUnit.test("Next and previous change step over hidden deletions", function (assert)
	{
		let s = setup();
		logicDocument.TrackRevisionsManager.ClearCurrentChange();
		logicDocument.SetDisplayModeInReview(mode.FinalEditable, false);
		AscTest.MoveCursorToParagraph(s.paragraph, true);

		logicDocument.GetNextRevisionChange();
		assert.strictEqual(selectedChange(), "Ins", "next change is the insertion, not the hidden deletion before it");

		logicDocument.GetNextRevisionChange();
		assert.strictEqual(selectedChange(), "Ins", "there is no further visible change: it stays");

		logicDocument.GetPrevRevisionChange();
		assert.strictEqual(selectedChange(), "Ins", "previous change skips the deletion as well");

		s = setup();
		logicDocument.TrackRevisionsManager.ClearCurrentChange();
		AscTest.MoveCursorToParagraph(s.paragraph, true);
		logicDocument.GetNextRevisionChange();
		assert.strictEqual(selectedChange(), "DEL", "with markup the deletion is the next change");
	});

});
