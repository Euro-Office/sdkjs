// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

// word/Local/api.js is only part of the desktop build, so the page loads it itself
$(function () {
	const logicDocument = AscTest.CreateLogicDocument();
	editor.macros = new AscCommon.CDocumentMacros();	// the writer asks for them
	const opened = [];
	window["AscDesktopEditor"] = { "OpenBinaryAsNewFile" : function (base64) { opened.push(base64); } };

	function letterWithField()
	{
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		AscTest.MoveCursorToParagraph(paragraph, true);
		logicDocument.Add_MailMergeField('Name');
		logicDocument.MailMergeMap = [{ Name : 'Anna' }, { Name : 'Bjørn' }, { Name : 'Clara' }];
		opened.length = 0;
	}

	function merge(from, to, isLongAction)
	{
		const api = {
			isLongAction : function () { return !!isLongAction; },
			WordControl  : { m_oLogicDocument : logicDocument }
		};
		return Asc.asc_docs_api.prototype.asc_DownloadAsMailMerge.call(api, Asc.c_oAscFileType.DOCX, from, to, true);
	}

	// Text is stored as UTF-16LE in the binary
	function textOf(base64)
	{
		const bytes = AscCommon.Base64.decode(base64);
		return new TextDecoder('utf-16le').decode(bytes) + new TextDecoder('utf-16le').decode(bytes.subarray(1));
	}

	QUnit.module('Mail merge in the desktop app');

	QUnit.test('opens the merged records in one new tab', function (assert) {
		letterWithField();
		assert.strictEqual(merge(0, 1), true);
		assert.strictEqual(opened.length, 1);
		const text = textOf(opened[0]);
		assert.ok(text.includes('Anna') && text.includes('Bjørn'), 'the records in the range are merged');
		assert.notOk(text.includes('Clara'), 'a record outside the range is not');
		assert.notOk(text.includes('«Name»'), 'no merge field is left');
	});

	QUnit.test('leaves the open document as it is', function (assert) {
		letterWithField();
		merge(0, 2);
		assert.strictEqual(AscTest.GetParagraphText(logicDocument.GetElement(0)), '«Name»');
	});

	QUnit.test('opens nothing without records or during a long action', function (assert) {
		letterWithField();
		assert.strictEqual(merge(0, 1, true), false);
		logicDocument.MailMergeMap = [];
		assert.strictEqual(merge(0, 99), false);
		assert.strictEqual(opened.length, 0);
	});
});
