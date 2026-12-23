/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	let logicDocument = AscTest.CreateLogicDocument();
	logicDocument.Comments.Set_Use(true);

	// adding and selecting comments tells the interface about it, the test editor has no interface
	if (!editor.sync_AddComment)
		editor.sync_AddComment = function() {};
	if (!editor.sync_RemoveComment)
		editor.sync_RemoveComment = function() {};

	function addComment(paragraph, start, end, text)
	{
		AscTest.SelectParagraphRange(paragraph, start, end);
		let data = new AscCommon.CCommentData();
		data.SetText(text);
		return logicDocument.AddComment(data, false);
	}

	function getText(id)
	{
		return logicDocument.Comments.Get_ById(id).GetData().GetText();
	}

	function clearDocument()
	{
		AscTest.ClearDocument();
		let comments = logicDocument.Comments.GetAllComments();
		for (let id in comments)
			logicDocument.Comments.Remove_ById(id);
		logicDocument.Comments.Set_Current(null);
	}

	function setupDocument()
	{
		clearDocument();
		let p1 = AscTest.CreateParagraph();
		let p2 = AscTest.CreateParagraph();
		let p3 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p1);
		logicDocument.PushToContent(p2);
		logicDocument.PushToContent(p3);
		AscTest.AddTextToParagraph(p1, "First paragraph");
		AscTest.AddTextToParagraph(p2, "Second paragraph");
		AscTest.AddTextToParagraph(p3, "Third paragraph");

		// added out of order on purpose: the order must follow the document, not the creation time
		addComment(p3, 0, 5, "third");
		addComment(p1, 0, 5, "first");
		addComment(p2, 0, 6, "second");
		logicDocument.RemoveSelection();
		logicDocument.Comments.Set_Current(null);
		return [p1, p2, p3];
	}

	function goTo(isNext)
	{
		let id = logicDocument.GotoComment(isNext);
		return id ? getText(id) : null;
	}

	QUnit.module("Comment navigation");

	QUnit.test("Next and previous follow the document order and wrap round", function (assert)
	{
		let paragraphs = setupDocument();
		AscTest.MoveCursorToParagraph(paragraphs[0], true);

		assert.strictEqual(goTo(true), "first", "From the start of the document, next is the first comment");
		assert.strictEqual(goTo(true), "second", "Then the second");
		assert.strictEqual(goTo(true), "third", "Then the third");
		assert.strictEqual(goTo(true), "first", "After the last comment it wraps to the first");
		assert.strictEqual(goTo(false), "third", "Previous from the first wraps to the last");
		assert.strictEqual(goTo(false), "second", "Previous goes back one");
	});

	QUnit.test("Navigation starts from where the cursor is", function (assert)
	{
		let paragraphs = setupDocument();

		AscTest.MoveCursorToParagraph(paragraphs[1], false);
		assert.strictEqual(goTo(true), "third", "From the end of the second paragraph, next is the third comment");

		AscTest.MoveCursorToParagraph(paragraphs[1], false);
		assert.strictEqual(goTo(false), "second", "From the end of the second paragraph, previous is the second comment");
	});

	QUnit.test("Navigation from inside a comment moves to the neighbouring comment", function (assert)
	{
		let paragraphs = setupDocument();

		AscTest.MoveCursorToParagraph(paragraphs[0], true);
		AscTest.MoveCursorRight(false, false, 2);
		assert.strictEqual(goTo(true), "second", "Next from inside the first comment is the second comment");

		AscTest.MoveCursorToParagraph(paragraphs[1], true);
		AscTest.MoveCursorRight(false, false, 3);
		assert.strictEqual(goTo(false), "second", "Previous from inside the second comment is the second comment");
	});

	QUnit.test("Nested comments follow the comments panel order", function (assert)
	{
		clearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.PushToContent(p);
		AscTest.AddTextToParagraph(p, "abcdefghij");
		let outerId = addComment(p, 1, 8, "outer").GetId();
		let innerId = addComment(p, 3, 5, "inner").GetId();
		logicDocument.RemoveSelection();
		logicDocument.Comments.Set_Current(null);

		let comments = logicDocument.Comments;
		assert.ok(comments.Get_ById(innerId).GetPosition() < comments.Get_ById(outerId).GetPosition(), "The panel lists the inner comment first");

		AscTest.MoveCursorToParagraph(p, true);
		assert.strictEqual(goTo(true), "inner", "Next from the start is the first comment in the panel");
		assert.strictEqual(goTo(true), "outer", "Then the second one");
		assert.strictEqual(goTo(true), "inner", "Then it wraps round");
		assert.strictEqual(goTo(false), "outer", "Previous goes back the same way");
	});

	function checkFromCursor(assert, paragraph, rows)
	{
		rows.forEach(function(row)
		{
			["next", "previous"].forEach(function(direction)
			{
				logicDocument.LastCommentJump = null;
				AscTest.MoveCursorToParagraph(paragraph, true);
				if (row.at)
					AscTest.MoveCursorRight(false, false, row.at);
				assert.strictEqual(goTo("next" === direction), row[direction], direction + " from position " + row.at);
			});
		});
	}

	QUnit.test("Next and previous from the cursor follow the panel order of nested comments", function (assert)
	{
		clearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.PushToContent(p);
		AscTest.AddTextToParagraph(p, "abcdefghijklmnopqrst");
		addComment(p, 1, 18, "A");
		addComment(p, 3, 5, "B");
		addComment(p, 10, 12, "C");
		logicDocument.RemoveSelection();
		logicDocument.Comments.Set_Current(null);

		// the panel lists B, C, A
		checkFromCursor(assert, p, [
			{at : 0, next : "B", previous : "A"},  // before all comments
			{at : 4, next : "C", previous : "B"},  // inside B
			{at : 7, next : "C", previous : "B"},  // inside A, between B and C
			{at : 11, next : "A", previous : "C"}, // inside C
			{at : 19, next : "B", previous : "A"}  // after all comments
		]);
	});

	QUnit.test("Next and previous from the cursor without nested comments", function (assert)
	{
		let paragraphs = setupDocument();
		checkFromCursor(assert, paragraphs[0], [
			{at : 0, next : "first", previous : "third"},  // at the start of the first comment
			{at : 2, next : "second", previous : "first"}, // inside the first comment
			{at : 10, next : "second", previous : "first"} // between the first and second comment
		]);
	});

	QUnit.test("Resolved comments are skipped while they are hidden", function (assert)
	{
		let paragraphs = setupDocument();
		let comments = logicDocument.Comments.GetAllComments();
		for (let id in comments)
		{
			if ("second" === comments[id].GetData().GetText())
			{
				let data = comments[id].GetData().Copy();
				data.SetSolved(true);
				comments[id].SetData(data);
			}
		}

		let isUseSolved = logicDocument.Comments.IsUseSolved();
		logicDocument.Comments.SetUseSolved(false);
		AscTest.MoveCursorToParagraph(paragraphs[0], false);
		assert.strictEqual(goTo(true), "third", "The resolved second comment is skipped");

		logicDocument.Comments.SetUseSolved(true);
		AscTest.MoveCursorToParagraph(paragraphs[0], false);
		assert.strictEqual(goTo(true), "second", "It is visited when resolved comments are shown");
		logicDocument.Comments.SetUseSolved(isUseSolved);
	});

	QUnit.test("Comments in a table cell and in a header", function (assert)
	{
		clearDocument();
		let p1 = AscTest.CreateParagraph();
		let table = AscTest.CreateTable(2, 2);
		let p2 = AscTest.CreateParagraph();
		logicDocument.PushToContent(p1);
		logicDocument.PushToContent(table);
		logicDocument.PushToContent(p2);
		AscTest.AddTextToParagraph(p1, "Before the table");
		AscTest.AddTextToParagraph(p2, "After the table");

		let cellParagraph = table.GetRow(1).GetCell(0).GetContent().GetElement(0);
		AscTest.AddTextToParagraph(cellParagraph, "In a cell");

		let headerContent = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr());
		// the test editor is not a document editor, so the new header does not know the document yet
		headerContent.SetLogicDocument(logicDocument);
		let headerParagraph = headerContent.GetElement(0);
		headerParagraph.GetLogicDocument();
		AscTest.AddTextToParagraph(headerParagraph, "In the header");

		// added out of order on purpose again
		addComment(headerParagraph, 0, 2, "header");
		addComment(p2, 0, 5, "after");
		addComment(cellParagraph, 0, 2, "cell");
		addComment(p1, 0, 6, "before");
		logicDocument.RemoveSelection();
		logicDocument.Comments.Set_Current(null);

		AscTest.MoveCursorToParagraph(p1, true);
		assert.strictEqual(goTo(true), "before", "Next from the start is the first body comment");
		assert.strictEqual(goTo(true), "cell", "Then the comment in the table cell");
		assert.strictEqual(goTo(true), "after", "Then the comment after the table");
		assert.strictEqual(goTo(true), "header", "The header comment comes after the body");
		assert.strictEqual(goTo(true), "before", "Next from the header wraps to the first body comment");
		assert.strictEqual(goTo(false), "header", "Previous from the first body comment wraps to the header");
		assert.strictEqual(goTo(false), "after", "Previous from the header goes back into the body");
		assert.strictEqual(goTo(false), "cell", "Then back into the table cell");

		AscTest.MoveCursorToParagraph(cellParagraph, false);
		assert.strictEqual(goTo(true), "after", "From the end of the cell, next is the comment after the table");
		AscTest.MoveCursorToParagraph(cellParagraph, false);
		assert.strictEqual(goTo(false), "cell", "From the end of the cell, previous is the cell comment");

		AscTest.MoveCursorToParagraph(headerParagraph, false);
		assert.strictEqual(goTo(true), "before", "From the end of the header, next wraps to the body");
		AscTest.MoveCursorToParagraph(p2, false);
		assert.strictEqual(goTo(true), "header", "From the end of the body, next is the header comment");
	});

	QUnit.test("Hidden comments are not visited", function (assert)
	{
		let paragraphs = setupDocument();
		AscTest.MoveCursorToParagraph(paragraphs[0], true);

		logicDocument.Comments.Set_Use(false);
		assert.strictEqual(goTo(true), null, "Next finds nothing while comments are hidden");
		assert.strictEqual(goTo(false), null, "Previous finds nothing while comments are hidden");

		logicDocument.Comments.Set_Use(true);
		assert.strictEqual(goTo(true), "first", "Shown again, next finds the first comment");
	});

	QUnit.test("A document without comments returns nothing", function (assert)
	{
		clearDocument();
		let paragraph = AscTest.CreateParagraph();
		logicDocument.PushToContent(paragraph);
		AscTest.AddTextToParagraph(paragraph, "No comments");
		logicDocument.Comments.Set_Current(null);
		assert.strictEqual(logicDocument.GetNextCommentId(true), null, "Next finds nothing");
		assert.strictEqual(logicDocument.GetNextCommentId(false), null, "Previous finds nothing");
	});
});
