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
});
