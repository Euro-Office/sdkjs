// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	function letterWithFields(recordsCount)
	{
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		AscTest.MoveCursorToParagraph(paragraph, true);
		logicDocument.Add_MailMergeField('Name');
		logicDocument.Add_MailMergeField('City');
		logicDocument.MailMergeMap = [];
		for (let index = 0; index < recordsCount; ++index)
			logicDocument.MailMergeMap.push({ Name : 'Name' + index, City : 'City' + index });
	}

	QUnit.module('Get_MailMergedDocument');

	QUnit.test('fills the fields of each letter with its own record', function (assert) {
		letterWithFields(3);
		const merged = logicDocument.Get_MailMergedDocument(0, 2);
		const texts = merged.Content.map(function (paragraph) { return AscTest.GetParagraphText(paragraph); })
			.filter(function (text) { return -1 !== text.indexOf('Name'); });
		assert.deepEqual(texts, ['Name0City0', 'Name1City1', 'Name2City2']);
	});

	QUnit.test('replaces each field once, however many records there are', function (assert) {
		letterWithFields(50);
		const replace = AscCommonWord.ParaField.prototype.Replace_MailMerge;
		let count = 0;
		AscCommonWord.ParaField.prototype.Replace_MailMerge = function () { ++count; return replace.apply(this, arguments); };
		logicDocument.Get_MailMergedDocument(0, 49);
		AscCommonWord.ParaField.prototype.Replace_MailMerge = replace;
		assert.strictEqual(count, 100, '50 letters with 2 fields each');
	});
});
