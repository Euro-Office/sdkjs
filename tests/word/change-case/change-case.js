/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

$(function () {

	let strSentenceCase		= "Lorem ipsum dolor sit amet, consectetur adipiscing elit. Donec tincidunt cursus lectus venenatis eleifend. Curabitur pretium pretium purus, vitae ultricies enim.";
	let strUpperCase		= "LOREM IPSUM DOLOR SIT AMET, CONSECTETUR ADIPISCING ELIT. DONEC TINCIDUNT CURSUS LECTUS VENENATIS ELEIFEND. CURABITUR PRETIUM PRETIUM PURUS, VITAE ULTRICIES ENIM.";
	let strLowerCase		= "lorem ipsum dolor sit amet, consectetur adipiscing elit. donec tincidunt cursus lectus venenatis eleifend. curabitur pretium pretium purus, vitae ultricies enim.";
	let strToggleCase		= "lOREM IPSUM DOLOR SIT AMET, CONSECTETUR ADIPISCING ELIT. dONEC TINCIDUNT CURSUS LECTUS VENENATIS ELEIFEND. cURABITUR PRETIUM PRETIUM PURUS, VITAE ULTRICIES ENIM.";
	let strCapitalizeWords	= "Lorem Ipsum Dolor Sit Amet, Consectetur Adipiscing Elit. Donec Tincidunt Cursus Lectus Venenatis Eleifend. Curabitur Pretium Pretium Purus, Vitae Ultricies Enim.";

	let logicDocument = AscTest.CreateLogicDocument();

	QUnit.module("Text");

	QUnit.test("Sentence case paragraph", function (assert)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strLowerCase);

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, strLowerCase.length);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.SentenceCase);

		assert.strictEqual(
			p.GetText().trim(),
			strSentenceCase,
			"Check sentence case"
		);
	});

	QUnit.test("Upper case paragraph", function (assert)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strSentenceCase);

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, strSentenceCase.length);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.UpperCase);

		assert.strictEqual(
			p.GetText().trim(),
			strUpperCase,
			"Check upper case"
		);
	});

	QUnit.test("Lower case paragraph", function (assert)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strToggleCase);

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, strToggleCase.length);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.LowerCase);

		assert.strictEqual(
			p.GetText().trim(),
			strLowerCase,
			"Check lower case"
		);
	});

	QUnit.test("Toggle case paragraph", function (assert)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strSentenceCase);

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, strSentenceCase.length);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.ToggleCase);

		assert.strictEqual(
			p.GetText().trim(),
			strToggleCase,
			"Check toggle case"
		);
	});

	QUnit.test("CapitalizeWords case paragraph", function (assert)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strSentenceCase);

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, strSentenceCase.length);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.CapitalizeWords);

		assert.strictEqual(
			p.GetText().trim(),
			strCapitalizeWords,
			"Check CapitalizeWords"
		);
	});

	QUnit.test("Sentence case", function (assert)
	{
		let strTest = 'two. hello'
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strTest);
		AscTest.MoveCursorToParagraph(p, true)

		AscTest.MoveCursorRight(true, false, 8);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.SentenceCase);

		assert.strictEqual(
			p.GetText().trim(),
			'Two. Hello',
			"Check sentence case"
		);
	});

	QUnit.test("Upper case", function (assert)
	{
		let strTest = 'One two. hello'
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strTest);
		AscTest.MoveCursorToParagraph(p, true)

		AscTest.MoveCursorRight(false, false, 4);
		AscTest.MoveCursorRight(true, false, 3);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.UpperCase);

		assert.strictEqual(
			p.GetText().trim(),
			'One TWO. hello',
			"Check upper case"
		);
	});

	QUnit.test("Lower case", function (assert)
	{
		let strTest = 'One Two. hello'
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strTest);
		AscTest.MoveCursorToParagraph(p, true)

		AscTest.MoveCursorRight(false, false, 4);
		AscTest.MoveCursorRight(true, false, 3);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.LowerCase);

		assert.strictEqual(
			p.GetText().trim(),
			'One two. hello',
			"Check upper case"
		);
	});

	QUnit.test("Toggle case", function (assert)
	{
		let strTest = 'One Two. hello'
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strTest);
		AscTest.MoveCursorToParagraph(p, true)

		AscTest.MoveCursorRight(false, false, 4);
		AscTest.MoveCursorRight(true, false, 3);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.ToggleCase);

		assert.strictEqual(
			p.GetText().trim(),
			'One tWO. hello',
			"Check toggle case"
		);
	});

	QUnit.test("CapitalizeWords case", function (assert)
	{
		let strTest = 'one two. hello'
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		AscTest.AddTextToParagraph(p, strTest);
		AscTest.MoveCursorToParagraph(p, true)

		AscTest.MoveCursorRight(true, false, 7);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.CapitalizeWords);

		assert.strictEqual(
			p.GetText().trim(),
			'One Two. hello',
			"Check CapitalizeWords case"
		);
	});

	QUnit.module("Math");
	AscCommonWord.b_DoAutoCorrectMathSymbols = true;

	function AddText(m, str)
	{
		let one = str.getUnicodeIterator();

		while (one.isInside()) {
			let oElement = new AscWord.CRunText(one.value());
			m.Add(oElement);
			one.next();
		}
	}

	QUnit.test("Sentence case math", function (assert)
	{
		let m = AscTest.CreateMath();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		p.AddToContent(0, m);
		AddText(m, "(abc. aaaaa)/2 ");

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, 30);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.SentenceCase);

		// in math punctuation dot t have so importance, as in regular text
		// and (3.xxx) may could be a number

		assert.strictEqual(
			m.Root.GetTextOfElement().GetText(),
			"(abc. aaaaa)/2",
			"Check sentence case"
		);
	});

	QUnit.test("Upper case math", function (assert)
	{
		let m = AscTest.CreateMath();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		p.AddToContent(0, m);
		AddText(m, "abc/def+2_(xyz.rt\\delta aaa+2) ");

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, 30);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.UpperCase);

		assert.strictEqual(
			m.Root.GetTextOfElement().GetText(),
			'abc/def+2_(xyz.rtδaaa+2)',
			"Check upper case"
		);
	});

	QUnit.test("Lower case math", function (assert)
	{
		let m = AscTest.CreateMath();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		p.AddToContent(0, m);
		AddText(m, "ABC/DEF+2_(XYZ.RTΔAAA+2) ");

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, 30);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.LowerCase);

		assert.strictEqual(
			m.Root.GetTextOfElement().GetText(),
			'ABC/DEF+2_(XYZ.RTΔAAA+2)',
			"Check upper case"
		);
	});

	QUnit.test("ToggleCase case math", function (assert)
	{
		let m = AscTest.CreateMath();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		p.AddToContent(0, m);
		AddText(m, "aBC/Def+2_(XyZ.RtΔAaA+2) ");

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, 30);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.ToggleCase);

		assert.strictEqual(
			m.Root.GetTextOfElement().GetText(),
			'aBC/Def+2_(XyZ.RtΔAaA+2)',
			"Check ToggleCase case"
		);
	});

	QUnit.test("CapitalizeWords case math", function (assert)
	{
		let m = AscTest.CreateMath();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		p.AddToContent(0, m);
		AddText(m, "aBC/Def+2_(XyZ.RtΔAaA+2) ");

		AscTest.MoveCursorToParagraph(p, true)
		AscTest.MoveCursorRight(true, false, 30);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.CapitalizeWords);

		assert.strictEqual(
			m.Root.GetTextOfElement().GetText(),
			'aBC/Def+2_(XyZ.RtΔAaA+2)',
			"Check CapitalizeWords case"
		);
	});

	QUnit.module("Next case (Shift+F3)");

	function createTextParagraph(text)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.AddTextToParagraph(p, text);
		AscTest.MoveCursorToParagraph(p, true);
		return p;
	}
	function checkCycle(assert, p, expected)
	{
		expected.forEach(function(text)
		{
			logicDocument.executeShortcut(Asc.c_oAscDocumentShortcutType.ChangeTextCase);
			assert.strictEqual(p.GetText().trim(), text, "Check " + text);
		});
	}

	QUnit.test("Default key is Shift+F3", function (assert)
	{
		let shortcuts = Asc.c_oAscDefaultShortcuts[Asc.c_oAscDocumentShortcutType.ChangeTextCase];
		assert.strictEqual(shortcuts.length, 1, "Check number of shortcuts");
		assert.strictEqual(shortcuts[0].keyCode, Asc.c_oAscKeyCodes.F3, "Check key");
		assert.deepEqual(
			[shortcuts[0].ctrlKey, shortcuts[0].shiftKey, shortcuts[0].altKey, shortcuts[0].commandKey],
			[false, true, false, false],
			"Check modifiers"
		);
		assert.strictEqual(AscCommon.getStringFromShortcutType(Asc.c_oAscDocumentShortcutType.ChangeTextCase), "ChangeTextCase", "Check name");
		assert.strictEqual(AscCommon.getShortcutTypeFromString("ChangeTextCase"), Asc.c_oAscDocumentShortcutType.ChangeTextCase, "Check type");
	});

	QUnit.test("Selected words go through all cases", function (assert)
	{
		let p = createTextParagraph("SPRACHEN KOLL");
		AscTest.MoveCursorRight(true, false, 13);
		checkCycle(assert, p, ["sprachen koll", "Sprachen Koll", "SPRACHEN KOLL", "sprachen koll"]);
	});

	QUnit.test("Mixed case goes to upper case first", function (assert)
	{
		let p = createTextParagraph("The latest News");
		AscTest.MoveCursorRight(true, false, 15);
		checkCycle(assert, p, ["THE LATEST NEWS", "the latest news", "The Latest News"]);
	});

	QUnit.test("Text with a full stop at the end uses sentence case", function (assert)
	{
		let p = createTextParagraph("HERE IT IS. READ THE NEWS.");
		AscTest.MoveCursorRight(true, false, 26);
		checkCycle(assert, p, ["here it is. read the news.", "Here it is. Read the news.", "HERE IT IS. READ THE NEWS."]);
	});

	QUnit.test("Word at the cursor, without a selection", function (assert)
	{
		let p = createTextParagraph("one two three");
		AscTest.MoveCursorRight(false, false, 5);
		checkCycle(assert, p, ["one Two three", "one TWO three", "one two three"]);
		assert.strictEqual(logicDocument.IsSelectionUse(), false, "Check that nothing is selected");
	});

	QUnit.test("End of a word and text without letters", function (assert)
	{
		let p = createTextParagraph("hello");
		AscTest.MoveCursorRight(false, false, 2);
		AscTest.MoveCursorRight(true, false, 3);
		checkCycle(assert, p, ["heLLO", "hello"]);

		p = createTextParagraph("2nd");
		AscTest.MoveCursorRight(true, false, 3);
		checkCycle(assert, p, ["2ND", "2nd"]);

		p = createTextParagraph("123");
		AscTest.MoveCursorRight(true, false, 3);
		checkCycle(assert, p, ["123"]);
	});

	QUnit.test("Letters without a single capital letter stay", function (assert)
	{
		let p = createTextParagraph("Gro\u00DFe Stra\u00DFe");
		AscTest.MoveCursorRight(true, false, 12);
		checkCycle(assert, p, ["GRO\u00DFE STRA\u00DFE", "gro\u00DFe stra\u00DFe", "Gro\u00DFe Stra\u00DFe"]);

		logicDocument.ChangeTextCase(Asc.c_oAscChangeTextCaseType.ToggleCase);
		assert.strictEqual(p.GetText().trim(), "gRO\u00DFE sTRA\u00DFE", "Check toggle case");
	});

	QUnit.test("Several paragraphs", function (assert)
	{
		let p2 = createTextParagraph("second line");
		let p1 = createTextParagraph("first line");
		AscTest.MoveCursorToParagraph(p1, true);
		AscTest.MoveCursorRight(true, false, 22);
		checkCycle(assert, p1, ["First Line"]);
		assert.strictEqual(p2.GetText().trim(), "Second Line", "Check second paragraph");
	});

	QUnit.test("One step to undo", function (assert)
	{
		let p = createTextParagraph("one two");
		AscTest.MoveCursorRight(true, false, 7);
		checkCycle(assert, p, ["One Two"]);
		logicDocument.Document_Undo();
		assert.strictEqual(p.GetText().trim(), "one two", "Check undo");
	});
})
