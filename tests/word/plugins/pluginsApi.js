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
	
	let PluginsApi = AscTest.Editor;
	
	PluginsApi.pluginMethod_GetAllAddinFields = AscCommon.DocumentEditorApi.prototype.pluginMethod_GetAllAddinFields.bind(PluginsApi);
	PluginsApi.pluginMethod_AddAddinField = AscCommon.DocumentEditorApi.prototype.pluginMethod_AddAddinField.bind(PluginsApi);
	PluginsApi.pluginMethod_UpdateAddinFields = AscCommon.DocumentEditorApi.prototype.pluginMethod_UpdateAddinFields.bind(PluginsApi);
	PluginsApi.pluginMethod_SelectAddinField = AscCommon.DocumentEditorApi.prototype.pluginMethod_SelectAddinField.bind(PluginsApi);
	PluginsApi.pluginMethod_RemoveAddinField = AscCommon.DocumentEditorApi.prototype.pluginMethod_RemoveAddinField.bind(PluginsApi);
	PluginsApi.pluginMethod_GetCurrentAddinField = AscCommon.DocumentEditorApi.prototype.pluginMethod_GetCurrentAddinField.bind(PluginsApi);
	PluginsApi.pluginMethod_RemoveFieldWrapper = AscCommon.DocumentEditorApi.prototype.pluginMethod_RemoveFieldWrapper.bind(PluginsApi);
	PluginsApi.pluginMethod_MoveCursorToField = AscCommon.DocumentEditorApi.prototype.pluginMethod_MoveCursorToField.bind(PluginsApi);
	PluginsApi.pluginMethod_MoveCursorOutsideField = AscCommon.DocumentEditorApi.prototype.pluginMethod_MoveCursorOutsideField.bind(PluginsApi);
	PluginsApi.pluginMethod_SetEditingRestrictions = AscCommon.DocumentEditorApi.prototype.pluginMethod_SetEditingRestrictions.bind(PluginsApi);
	PluginsApi.pluginMethod_GetCurrentBookmark = AscCommon.DocumentEditorApi.prototype.pluginMethod_GetCurrentBookmark.bind(PluginsApi);
	PluginsApi.pluginMethod_GetCurrentWord = AscCommon.DocumentEditorApi.prototype.pluginMethod_GetCurrentWord.bind(PluginsApi);
	PluginsApi.pluginMethod_GetCurrentSentence = AscCommon.DocumentEditorApi.prototype.pluginMethod_GetCurrentSentence.bind(PluginsApi);
	PluginsApi.pluginMethod_ReplaceCurrentWord = AscCommon.DocumentEditorApi.prototype.pluginMethod_ReplaceCurrentWord.bind(PluginsApi);
	PluginsApi.pluginMethod_ReplaceCurrentSentence = AscCommon.DocumentEditorApi.prototype.pluginMethod_ReplaceCurrentSentence.bind(PluginsApi);
	
	let logicDocument = AscTest.CreateLogicDocument();
	logicDocument.RemoveFromContent(0, logicDocument.GetElementsCount(), false);
	
	function MoveToNewParagraph()
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(logicDocument.GetElementsCount(), p);
		p.SetThisElementCurrent();
		return p;
	}
	
	QUnit.module("Test plugins api");
	
	QUnit.test("Test work with addin fields", function (assert)
	{
		MoveToNewParagraph();
		
		assert.strictEqual(PluginsApi.pluginMethod_GetAllAddinFields().length, 0, "Check addin fields in empty document");
		
		MoveToNewParagraph();
		PluginsApi.pluginMethod_AddAddinField({"Value" : "Test addin", "Content" : 123});
		
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields(),
			[
				{"FieldId" : "1", "Value" : "Test addin", "Content" : "123"}
			],
			"Add addin field and check get function");
		
		MoveToNewParagraph();
		assert.strictEqual(logicDocument.GetAllFields().length, 1, "Check the number of all fields");
		logicDocument.AddFieldWithInstruction("PAGE");
		assert.strictEqual(logicDocument.GetAllFields().length, 2, "Add PAGE field and check the number of all fields");
		
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields().length, 1, "Check the number of addin fields");
		
		MoveToNewParagraph();
		PluginsApi.pluginMethod_AddAddinField({"Value" : "Addin №2", "Content" : "This is the second addin field"});
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields(),
			[
				{"FieldId" : "1", "Value" : "Test addin", "Content" : "123"},
				{"FieldId" : "3", "Value" : "Addin №2", "Content" : "This is the second addin field"}
			],
			"Add addin field and check get function");
		
		PluginsApi.pluginMethod_UpdateAddinFields(
			[
				{"FieldId" : "1", "Value" : "Addin №1", "Content" : "This is the first addin field"},
			],
			"Add addin field and check get function");
		
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields(),
			[
				{"FieldId" : "1", "Value" : "Addin №1", "Content" : "This is the first addin field"},
				{"FieldId" : "3", "Value" : "Addin №2", "Content" : "This is the second addin field"}
			],
			"Change the first adding and check get function");
		
		PluginsApi.pluginMethod_SelectAddinField("1");
		assert.strictEqual(logicDocument.GetSelectedText(), "This is the first addin field", "Check addin field selection");
		
		PluginsApi.pluginMethod_SelectAddinField("25");
		assert.strictEqual(logicDocument.GetSelectedText(), "This is the first addin field", "Check addin field selection");
		
		PluginsApi.pluginMethod_SelectAddinField("3");
		assert.strictEqual(logicDocument.GetSelectedText(), "This is the second addin field", "Check addin field selection");
		
		logicDocument.RemoveFromContent(1, 1);
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields(),
			[
				{"FieldId" : "3", "Value" : "Addin №2", "Content" : "This is the second addin field"}
			],
			"Remove the paragraph with the first field and check get addin function");
		
		PluginsApi.pluginMethod_RemoveAddinField("3");
		assert.deepEqual(PluginsApi.pluginMethod_GetAllAddinFields(),
			[],
			"Remove the first add-in field");
		
	});

	QUnit.test("Test addin fields in header/footer", function (assert)
	{
		AscTest.ClearDocument();
		MoveToNewParagraph();

		let sectPr = logicDocument.GetFinalSectPr();
		let header = AscTest.CreateDefaultHeader(sectPr);
		header.Set_CurrentElement(false, 0);
		
		logicDocument.Set_DocumentDefaultTab(35.45);

		let addinFieldData = {"FieldId": "1", "Value": "Addin №1", "Content": "This is the first addin field"};
		PluginsApi.pluginMethod_AddAddinField(addinFieldData);

		logicDocument.RemoveSelection();
		logicDocument.Document_UpdateInterfaceState();

		let fields = PluginsApi.pluginMethod_GetAllAddinFields();
		assert.strictEqual(fields.length, 1, "Check one addin field in header");
		assert.strictEqual(fields[0].Value, "Addin №1", "Check Value");
		assert.strictEqual(fields[0].Content, "This is the first addin field", "Check Content from header field");
	});

	QUnit.test("Test RemoveFieldWrapper", function(assert)
	{
		AscTest.ClearDocument();
		MoveToNewParagraph();
		assert.strictEqual(logicDocument.GetAllFields().length, 0, "Check the number of all fields in the empty document");
		
		MoveToNewParagraph();
		logicDocument.AddFieldWithInstruction("PAGE");
		
		let p = MoveToNewParagraph();
		let field = logicDocument.AddFieldWithInstruction("PAGE");
		assert.strictEqual(logicDocument.GetAllFields().length, 2, "Add two PAGE fields and check count of all fields");
		
		logicDocument.UpdateFields(false);
		
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "Check the text of the third paragraph");
		
		let fieldId = field.GetFieldId();
		PluginsApi.pluginMethod_RemoveFieldWrapper(fieldId);
		assert.strictEqual(logicDocument.GetAllFields().length, 1, "Remove field wrapper from second field and check number of fields");
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "Check the text of the third paragraph");
	});
	
	QUnit.test("Test MoveCursorToField / MoveCursorOutsideField", function(assert)
	{
		AscTest.ClearDocument();
		MoveToNewParagraph();

		const fieldData = PluginsApi.pluginMethod_AddAddinField({"Value": "test-field", "Content": "Inside the field"});
		const fieldId = fieldData.FieldId;

		PluginsApi.pluginMethod_MoveCursorToField(fieldId, true);
		let currentField = PluginsApi.pluginMethod_GetCurrentAddinField();
		assert.notStrictEqual(currentField, null, "Check cursor is inside the field after MoveCursorToField to beginning");
		assert.strictEqual(currentField.FieldId, fieldId, "Check current field matches the expected field after moving to beginning");

		PluginsApi.pluginMethod_MoveCursorToField(fieldId, false);
		currentField = PluginsApi.pluginMethod_GetCurrentAddinField();
		assert.notStrictEqual(currentField, null, "Check cursor is inside the field after MoveCursorToField to end");

		PluginsApi.pluginMethod_MoveCursorOutsideField(fieldId, true);
		currentField = PluginsApi.pluginMethod_GetCurrentAddinField();
		assert.strictEqual(currentField, null, "Check cursor is outside the field after MoveCursorOutsideField before the field");

		PluginsApi.pluginMethod_MoveCursorToField(fieldId, false);
		PluginsApi.pluginMethod_MoveCursorOutsideField(fieldId, false);
		currentField = PluginsApi.pluginMethod_GetCurrentAddinField();
		assert.strictEqual(currentField, null, "Check cursor is outside the field after MoveCursorOutsideField after the field");
	});

	QUnit.test("Test the field cursor methods without a matching field", function(assert)
	{
		AscTest.ClearDocument();
		const p = MoveToNewParagraph();
		const cursor = () => JSON.stringify(logicDocument.GetContentPosition(false, false).map(item => item.Position));

		// Plugins send their parameters as JSON, so undefined arrives as null
		[undefined, null, "", "unknown", 5].forEach(function(fieldId)
		{
			PluginsApi.pluginMethod_MoveCursorToField(fieldId, true);
			PluginsApi.pluginMethod_MoveCursorOutsideField(fieldId, true);
		});
		assert.strictEqual(logicDocument.GetCurrentParagraph(), p, "Nothing happens in a document without fields");

		PluginsApi.pluginMethod_AddAddinField({"Value" : "first", "Content" : "one"});
		const p2 = MoveToNewParagraph();
		PluginsApi.pluginMethod_MoveCursorToField(null, true);
		assert.strictEqual(logicDocument.GetCurrentParagraph(), p2, "No field ID and the cursor is in no field: stay");

		const second = PluginsApi.pluginMethod_AddAddinField({"Value" : "second", "Content" : "two"});
		PluginsApi.pluginMethod_MoveCursorToField(second.FieldId, false);
		const before = cursor();
		PluginsApi.pluginMethod_MoveCursorToField("unknown", true);
		assert.strictEqual(cursor(), before, "An unknown field ID does not move the cursor in the current field");
		PluginsApi.pluginMethod_MoveCursorToField(null, true);
		assert.strictEqual(logicDocument.GetCurrentParagraph(), p2, "No field ID: the current field");
		assert.notStrictEqual(cursor(), before, "The cursor moved to its beginning");

		PluginsApi.pluginMethod_MoveCursorOutsideField(second.FieldId, null);
		assert.true(p2.IsCursorAtBegin(), "The cursor goes before the field unless told otherwise");
	});

	QUnit.test("Test AddAddinField with invalid data", function(assert)
	{
		AscTest.ClearDocument();
		MoveToNewParagraph();
		[undefined, null, {}, {"Content" : "text"}, {"Value" : ""}].forEach(function(data)
		{
			assert.strictEqual(PluginsApi.pluginMethod_AddAddinField(data), null, "No field for " + JSON.stringify(data));
		});
		assert.strictEqual(logicDocument.GetAllFields().length, 0, "The document has no fields");
	});

	QUnit.test("Test SetEditingRestrictions", function(assert)
	{
		AscTest.ClearDocument();
		MoveToNewParagraph();
		
		assert.strictEqual(logicDocument.CanEdit(), true, "Check if we can edit new document");
		
		PluginsApi.pluginMethod_SetEditingRestrictions("readOnly");
		assert.strictEqual(logicDocument.CanEdit(), false, "Set read only restriction and check if we can edit document");
		
		// Set to none to pass subsequent tests
		PluginsApi.pluginMethod_SetEditingRestrictions("none");
	});
	
	QUnit.test("Test CurrenWord/CurrentSentence", function(assert)
	{
		AscTest.ClearDocument();
		let p = MoveToNewParagraph();
		AscTest.EnterText("Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.    Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat. Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur. Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.");
		
		AscTest.MoveCursorToParagraph(p, true);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "Lorem", "Check current word at the start of the paragraph");
		AscTest.MoveCursorRight(false, false, 6);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "ipsum", "Move cursor right(6) and check current word on the left edge of the word");
		AscTest.MoveCursorRight(false, false, 5);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "ipsum", "Move cursor right(5) and check current word on the right edge of the word");
		AscTest.MoveCursorToParagraph(p, false);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), ".", "Check current word at the end of the paragraph");
		AscTest.MoveCursorLeft(false, false, 1);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "laborum", "Move cursor left and check current word");
		
		AscTest.MoveCursorToParagraph(p, true);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(),
			"Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.",
			"Check current sentence at the start of the paragraph");
		
		AscTest.MoveCursorToParagraph(p, false);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(),
			"",
			"Check current sentence at the end of the paragraph");
		
		AscTest.MoveCursorLeft(false, false, 5);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(),
			"Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.",
			"Move cursor left(5) and check current sentence");
		
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 123);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(),
			"Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",
			"Move to the start of the second sentence and check it");
		
		AscTest.ClearDocument();
		p = MoveToNewParagraph();
		AscTest.EnterText("Test text");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 2);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "Test", "Add new paragraph and check current word");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "Test text", "Check current sentence");
		
		logicDocument.AddFieldWithInstruction("PAGE");
		AscTest.Recalculate();
		AscTest.MoveCursorToParagraph(p, true);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentWord(), "Te", "Add hidden complex field in the middle of word 'Test' and check current word");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "Te1st text", "Check current sentence");
		
		
		AscTest.ClearDocument();
		p = MoveToNewParagraph();
		AscTest.EnterText("Test text");

		AscTest.MoveCursorToParagraph(p, true);
		PluginsApi.pluginMethod_ReplaceCurrentWord("First");
		assert.strictEqual(AscTest.GetParagraphText(p), "First text", "Replace current word at the start of the paragraph");
		
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 2);
		PluginsApi.pluginMethod_ReplaceCurrentWord("Second");
		assert.strictEqual(AscTest.GetParagraphText(p), "Second text", "Replace current word at the second position of the paragraph");
		
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 3);
		PluginsApi.pluginMethod_ReplaceCurrentWord("123", "afterCursor");
		assert.strictEqual(AscTest.GetParagraphText(p), "Sec123 text", "Replace the part of the word after cursor");
		
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 3);
		PluginsApi.pluginMethod_ReplaceCurrentWord("654", "beforeCursor");
		assert.strictEqual(AscTest.GetParagraphText(p), "654123 text", "Replace the part of the word before cursor");
		
		
		AscTest.ClearDocument();
		p = MoveToNewParagraph();
		AscTest.EnterText("The quick brown fox jumps over the lazy dog. The five boxing wizards jump quickly. Eat more of those fresh french loafs and drink a tea!");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 16);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("entirely"), "The quick brown fox jumps over the lazy dog.", "Check current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("afterCursor"), "fox jumps over the lazy dog.", "Check the right part of the current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("beforeCursor"), "The quick brown ", "Check the left part of the current sentence");
		
		AscTest.MoveCursorRight(false, false, 28);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("entirely"), "The five boxing wizards jump quickly.", "Check current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("afterCursor"), "The five boxing wizards jump quickly.", "Check the right part of the current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("beforeCursor"), "", "Check the left part of the current sentence");
		
		AscTest.MoveCursorToParagraph(p, false);
		AscTest.MoveCursorLeft(false, false, 1);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("entirely"), "Eat more of those fresh french loafs and drink a tea!", "Check current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("afterCursor"), "!", "Check the right part of the current sentence");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence("beforeCursor"), "Eat more of those fresh french loafs and drink a tea", "Check the left part of the current sentence");
		
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 16);
		PluginsApi.pluginMethod_ReplaceCurrentSentence("The slow yellow rabbit jumps over the fluffy cat!", "entirely");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "The five boxing wizards jump quickly.", "Replace first sentence and check next sentence.");
		AscTest.MoveCursorLeft(false, false, 5);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "The slow yellow rabbit jumps over the fluffy cat!", "Check replaced sentence.");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 58);
		PluginsApi.pluginMethod_ReplaceCurrentSentence("The eight", "beforeCursor");
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "The eight boxing wizards jump quickly.", "Replace left part of the sentence.");
		PluginsApi.pluginMethod_ReplaceCurrentSentence(" relaxing wizards jump slowly.", "afterCursor");
		AscTest.MoveCursorLeft(false, false, 5);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentSentence(), "The eight relaxing wizards jump slowly.", "Replace right part of the sentence.");
		
		AscTest.ClearDocument();
		p = MoveToNewParagraph();
		AscTest.EnterText("The quick brown fox jumps over the lazy dog. The five boxing wizards jump quickly. Eat more of those fresh french loafs and drink a tea!");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 64);
		PluginsApi.pluginMethod_ReplaceCurrentSentence("The five boxing wizards jump quickly.", "entirely");
		assert.strictEqual(AscTest.GetParagraphText(p), "The quick brown fox jumps over the lazy dog. The five boxing wizards jump quickly. Eat more of those fresh french loafs and drink a tea!", "Replace sentence on itself and check all text");
		
		
	})
	
	
	QUnit.test("Test GetCurrentBookmark with a selection", function(assert)
	{
		AscTest.ClearDocument();
		let p = MoveToNewParagraph();
		AscTest.AddTextToParagraph(p, "abcdefghij");
		AscTest.SelectParagraphRange(p, 2, 5);
		logicDocument.AddBookmark("cde");
		
		AscTest.SelectParagraphRange(p, 3, 4);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), "cde", "Selection inside the bookmark");
		
		AscTest.SelectParagraphRange(p, 4, 6);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), "cde", "Selection that overlaps the bookmark end");
		
		AscTest.SelectParagraphRange(p, 5, 6);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), null, "Selection that starts where the bookmark ends");
		
		AscTest.SelectParagraphRange(p, 1, 2);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), null, "Selection that ends where the bookmark starts");
	});
	
	QUnit.test("Test GetCurrentBookmark with a selection and an empty bookmark", function(assert)
	{
		AscTest.ClearDocument();
		let p = MoveToNewParagraph();
		AscTest.AddTextToParagraph(p, "abcdefghij");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 3);
		logicDocument.AddBookmark("empty");
		
		AscTest.SelectParagraphRange(p, 2, 4);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), "empty", "Selection around the bookmark");
		
		AscTest.SelectParagraphRange(p, 1, 3);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), null, "Selection that ends at the bookmark");
		
		AscTest.SelectParagraphRange(p, 3, 5);
		assert.strictEqual(PluginsApi.pluginMethod_GetCurrentBookmark(), null, "Selection that starts at the bookmark");
	});
	
});
