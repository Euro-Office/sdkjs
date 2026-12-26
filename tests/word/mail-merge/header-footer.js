// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	function addMergeField(paragraph, name)
	{
		const field = new AscCommonWord.ParaField(AscWord.fieldtype_MERGEFIELD, [name], []);
		const run = new AscCommonWord.ParaRun();
		run.AddText('«' + name + '»');
		field.Add_ToContent(0, run);
		logicDocument.Register_Field(field);
		paragraph.AddToContent(paragraph.GetElementsCount() - 1, field);
	}

	// A letter with the field Name in its body, its header and its footer
	function letterWithHeaderAndFooter(recordsCount)
	{
		AscTest.ClearDocument();
		const body = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, body);
		addMergeField(body, 'Name');

		const sectPr = logicDocument.GetFinalSectPr();
		addMergeField(AscTest.CreateDefaultHeader(sectPr).GetElement(0), 'Name');
		const footer = new AscCommonWord.CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.DrawingDocument, AscCommon.hdrftr_Footer);
		sectPr.Set_Footer_Default(footer);
		addMergeField(footer.GetContent().GetElement(0), 'Name');

		logicDocument.MailMergeMap = [];
		for (let index = 0; index < recordsCount; ++index)
			logicDocument.MailMergeMap.push({ Name : 'Name' + index });
	}

	function text(hdrFtr)
	{
		return hdrFtr ? AscTest.GetParagraphText(hdrFtr.GetContent().GetElement(0)) : null;
	}

	// The section properties of the merged document: one per letter and the final one
	function sections(merged)
	{
		const result = [];
		merged.Content.forEach(function (element) {
			const sectPr = element.Get_SectionPr && element.Get_SectionPr();
			if (sectPr)
				result.push(sectPr);
		});
		result.push(merged.SectPr);
		return result;
	}

	QUnit.module('Get_MailMergedDocument: headers and footers');

	QUnit.test('fills the fields in the header and footer of each letter', function (assert) {
		letterWithHeaderAndFooter(3);
		const merged = logicDocument.Get_MailMergedDocument(0, 2);
		const all = sections(merged);
		assert.strictEqual(all.length, 4, 'a section per letter and the final one');
		assert.deepEqual(all.slice(0, 3).map(function (sectPr) { return text(sectPr.Get_Header_Default()); }),
			['Name0', 'Name1', 'Name2'], 'headers of the letters');
		assert.deepEqual(all.slice(0, 3).map(function (sectPr) { return text(sectPr.Get_Footer_Default()); }),
			['Name0', 'Name1', 'Name2'], 'footers of the letters');
	});

	QUnit.test('the final section shows the last letter, not the template', function (assert) {
		letterWithHeaderAndFooter(3);
		const templateHeader = logicDocument.GetFinalSectPr().Get_Header_Default();
		const merged = logicDocument.Get_MailMergedDocument(0, 2);
		const header = merged.SectPr.Get_Header_Default();
		assert.ok(header && header !== templateHeader, 'the merged document has its own header');
		assert.strictEqual(text(header), 'Name2');
		assert.strictEqual(text(merged.SectPr.Get_Footer_Default()), 'Name2');
		assert.strictEqual(text(templateHeader), '«Name»', 'the template keeps its field');
	});

	QUnit.test('Api.MailMerge ends the document with the last letter\'s header and footer', function (assert) {
		letterWithHeaderAndFooter(2);
		AscBuilder.Word.Api.MailMerge();

		const all = sections(logicDocument);
		assert.deepEqual(all.map(function (sectPr) { return text(sectPr.Get_Header_Default()); }),
			['Name0', 'Name1', 'Name1'], 'headers of the letters and of the final section');
		assert.strictEqual(text(logicDocument.SectPr.Get_Footer_Default()), 'Name1', 'footer of the final section');
	});

	QUnit.test('Api.MailMerge without recipients returns false and keeps the template', function (assert) {
		const Api = AscBuilder.Word.Api;
		[null, []].forEach(function (recipients) {
			letterWithHeaderAndFooter(0);
			logicDocument.MailMergeMap = recipients;
			const name = recipients ? 'no records' : 'no data loaded';
			assert.strictEqual(Api.MailMerge(), false, name + ': MailMerge()');
			assert.strictEqual(Api.MailMerge(0, 0), false, name + ': MailMerge(0, 0)');
			assert.strictEqual(AscTest.GetParagraphText(logicDocument.Content[0]), '«Name»', name + ': the template is left as it was');
		});
	});

	QUnit.test('Api.MailMerge with an index that is not a whole number after it is cut to the list returns false and keeps the template', function (assert) {
		const Api = AscBuilder.Word.Api;
		[[0.5, 1], [0, 0.5], [NaN, 1], [0, NaN], ['bad', 1]].forEach(function (range) {
			letterWithHeaderAndFooter(2);
			const name = 'MailMerge(' + range.map(String).join(', ') + ')';
			assert.strictEqual(Api.MailMerge(range[0], range[1]), false, name);
			assert.strictEqual(AscTest.GetParagraphText(logicDocument.Content[0]), '«Name»', name + ': the template is left as it was');
		});
	});

	QUnit.test('Api.MailMerge still takes an index range that is cut to the list, also a fraction that is cut away', function (assert) {
		const Api = AscBuilder.Word.Api;
		[[[0, Infinity], ['Name0', 'Name1']], [['1', '1'], ['Name1']], [[-5, 0], ['Name0']], [[-0.5, 0], ['Name0']], [[0, 1.5], ['Name0', 'Name1']]].forEach(function (item) {
			letterWithHeaderAndFooter(2);
			const range = item[0];
			const name = 'MailMerge(' + range.map(function (value) { return 'string' === typeof value ? JSON.stringify(value) : String(value); }).join(', ') + ')';
			assert.strictEqual(Api.MailMerge(range[0], range[1]), true, name);
			const texts = logicDocument.Content.filter(function (element) { return element.IsParagraph(); })
				.map(AscTest.GetParagraphText).filter(function (text) { return text; });
			assert.deepEqual(texts, item[1], name + ': the letters');
		});
	});

	// The texts of the document: its paragraphs, and the headers and footers of all its sections
	function allTexts(document)
	{
		const texts = document.Content.filter(function (element) { return element.IsParagraph(); }).map(AscTest.GetParagraphText);
		sections(document).forEach(function (sectPr) {
			texts.push(text(sectPr.Get_Header_Default()), text(sectPr.Get_Footer_Default()));
		});
		return texts;
	}

	QUnit.test('Api.MailMerge letter by letter with the template restored in between', function (assert) {
		letterWithHeaderAndFooter(2);
		const Api = AscBuilder.Word.Api;
		const template = Api.GetMailMergeTemplateDocContent();

		Api.MailMerge(0, 0);
		assert.ok(-1 !== allTexts(logicDocument).indexOf('Name0'), 'the first letter');

		Api.ReplaceDocumentContent(template);
		const final = logicDocument.SectPr;
		assert.deepEqual([AscTest.GetParagraphText(logicDocument.Content[0]), text(final.Get_Header_Default()), text(final.Get_Footer_Default())],
			['«Name»', '«Name»', '«Name»'], 'the template is back in the body, header and footer');

		Api.MailMerge(1, 1);
		const texts = allTexts(logicDocument);
		assert.strictEqual(texts.join('|').indexOf('Name0'), -1, 'nothing of the first letter in the second: ' + texts.join('|'));
		assert.ok(-1 !== texts.indexOf('Name1'), 'the second letter');
	});

	QUnit.test('ReplaceDocumentContent with other content keeps the final section', function (assert) {
		letterWithHeaderAndFooter(1);
		const header = logicDocument.SectPr.Get_Header_Default();
		const content = new AscWord.CDocumentContent();
		content.GetElement(0).AddToContentToEnd(AscTest.CreateRun());
		AscBuilder.Word.Api.ReplaceDocumentContent(new AscBuilder.ApiDocumentContent(content));
		assert.strictEqual(logicDocument.SectPr.Get_Header_Default(), header, 'the same header');
		assert.strictEqual(text(header), '«Name»');
	});

	// A complex merge field at the end of the paragraph
	function addComplexMergeField(paragraph, name)
	{
		const run = AscTest.CreateRun();
		const chars = [fldchartype_Begin, fldchartype_Separate, fldchartype_End].map(function (type) {
			return new ParaFieldChar(type, logicDocument);
		});
		run.AddToContent(-1, chars[0]);
		run.AddInstrText(' MERGEFIELD ' + name + ' ');
		run.AddToContent(-1, chars[1]);
		run.AddText('«' + name + '»');
		run.AddToContent(-1, chars[2]);
		chars.forEach(function (char) { char.SetRun(run); });
		paragraph.AddToContent(paragraph.Content.length - 1, run);
	}

	QUnit.test('Api.MailMerge letter by letter with complex fields, restoring the same template each time', function (assert) {
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		const body = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, body);
		addComplexMergeField(body, 'Name');
		const sectPr = logicDocument.GetFinalSectPr();
		addComplexMergeField(AscTest.CreateDefaultHeader(sectPr).GetElement(0), 'Name');
		const footer = new AscCommonWord.CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.DrawingDocument, AscCommon.hdrftr_Footer);
		sectPr.Set_Footer_Default(footer);
		addComplexMergeField(footer.GetContent().GetElement(0), 'Name');
		logicDocument.MailMergeMap = [{ Name : 'Clara' }, { Name : 'Anna' }, { Name : 'Bo' }];

		const Api = AscBuilder.Word.Api;
		const template = Api.GetMailMergeTemplateDocContent();
		const names = ['Clara', 'Anna', 'Bo'];
		[0, 1, 2, 2].forEach(function (index) {
			Api.MailMerge(index, index);
			const texts = allTexts(logicDocument).join('|');
			names.forEach(function (name) {
				assert.strictEqual(-1 !== texts.indexOf(name), name === names[index], names[index] + ': ' + name + ' in ' + texts);
			});
			const merged = logicDocument.SectPr;
			assert.deepEqual([AscTest.GetParagraphText(logicDocument.Content[0]), text(merged.Get_Header_Default()), text(merged.Get_Footer_Default())],
				[names[index], names[index], names[index]], names[index] + ' in the body, header and footer');

			Api.ReplaceDocumentContent(template);
			const final = logicDocument.SectPr;
			assert.deepEqual([AscTest.GetParagraphText(logicDocument.Content[0]), text(final.Get_Header_Default()), text(final.Get_Footer_Default())],
				['«Name»', '«Name»', '«Name»'], 'the template is back after ' + names[index]);
		});
	});
});
