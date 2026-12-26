// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	// The preview reports to the interface, which these tests do not have
	editor.sync_PreviewMailMergeResult = function () {};
	editor.sync_EndPreviewMailMergeResult = function () {};

	const records = [{ Name : 'Anna', City : 'Ishøj' }, { Name : 'Bo', City : 'Vallensbæk' }];

	// Adds a run to the paragraph. Its items are text, {instr : '...'} for field code, field chars and other run elements.
	function addRun(paragraph, items, bold)
	{
		const run = AscTest.CreateRun();
		if (bold)
			run.SetBold(true);

		items.forEach(function (item) {
			if (typeof item === 'string')
			{
				run.AddText(item);
			}
			else if (item.instr)
			{
				run.AddInstrText(item.instr);
			}
			else
			{
				run.AddToContent(-1, item);
				if (item.SetRun)
					item.SetRun(run);
			}
		});
		paragraph.AddToContent(paragraph.Content.length - 1, run);
		return run;
	}

	function fieldChars()
	{
		return {
			begin    : new ParaFieldChar(fldchartype_Begin, logicDocument),
			separate : new ParaFieldChar(fldchartype_Separate, logicDocument),
			end      : new ParaFieldChar(fldchartype_End, logicDocument)
		};
	}

	// A complex merge field with each part in its own run and a bold result
	function addComplexField(paragraph, name)
	{
		const chars = fieldChars();
		addRun(paragraph, [chars.begin]);
		addRun(paragraph, [{ instr : ' MERGEFIELD ' + name + ' \\* MERGEFORMAT ' }]);
		addRun(paragraph, [chars.separate]);
		addRun(paragraph, ['«' + name + '»'], true);
		addRun(paragraph, [chars.end]);
	}

	function addSimpleField(paragraph, name)
	{
		const field = new AscCommonWord.ParaField(AscWord.fieldtype_MERGEFIELD, [name], []);
		const run = AscTest.CreateRun();
		run.AddText('«' + name + '»');
		field.Add_ToContent(0, run);
		logicDocument.Register_Field(field);
		paragraph.AddToContent(paragraph.Content.length - 1, field);
	}

	function newTemplate()
	{
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		logicDocument.MailMergeMap = records;
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		return paragraph;
	}

	// The texts of the merged letters: the paragraphs that do not end a section
	function letters(merged)
	{
		return merged.Content.filter(function (element, index) {
			return element.IsParagraph() && !element.Get_SectionPr() && index < merged.Content.length - 1;
		}).map(AscTest.GetParagraphText);
	}

	QUnit.module('Get_MailMergedDocument: complex merge fields');

	QUnit.test('fills a complex field whose parts are in their own runs', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'Name');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Hello Anna', 'Hello Bo']);
		assert.ok(AscTest.GetParagraphText(paragraph).indexOf('«Name»') !== -1, 'the template keeps its field');
	});

	QUnit.test('the value keeps the formatting of the result', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'Name');

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		const valueRun = letter.Content.find(function (run) { return run.GetText && 'Anna' === run.GetText(); });
		assert.ok(valueRun, 'the value is a run of its own');
		assert.strictEqual(valueRun && valueRun.Get_CompiledPr(false).Bold, true, 'bold as the result');
	});

	QUnit.test('fills a complex field that shares its run with other text', function (assert) {
		const paragraph = newTemplate();
		const chars = fieldChars();
		addRun(paragraph, ['Hello ', chars.begin, { instr : ' MERGEFIELD Name ' }, chars.separate, '«Name»', chars.end, '!']);

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Hello Anna!', 'Hello Bo!']);
	});

	QUnit.test('a field without a value in the record is emptied', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'Missing');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Hello ', 'Hello ']);
	});

	QUnit.test('simple and complex fields in the same letter', function (assert) {
		const paragraph = newTemplate();
		addSimpleField(paragraph, 'Name');
		addRun(paragraph, [', ']);
		addComplexField(paragraph, 'City');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Anna, Ishøj', 'Bo, Vallensbæk']);
	});

	QUnit.test('fills complex fields in a table, a footnote and the header', function (assert) {
		newTemplate();

		const table = AscTest.CreateTable(1, 1);
		logicDocument.AddToContent(0, table);
		const cellParagraph = table.GetRow(0).GetCell(0).GetContent().GetElement(0);
		addComplexField(cellParagraph, 'Name');

		const footnote = logicDocument.Footnotes.CreateFootnote();
		addComplexField(footnote.GetElement(0), 'City');
		const footnoteRun = addRun(logicDocument.GetElement(1), ['Note']);
		footnoteRun.AddToContent(footnoteRun.GetElementsCount(), new AscWord.CRunFootnoteReference(footnote));

		const header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr());
		addComplexField(header.GetElement(0), 'Name');

		const merged = logicDocument.Get_MailMergedDocument();
		const tables = merged.Content.filter(function (element) { return element.IsTable(); });
		assert.deepEqual(tables.map(function (t) {
			return AscTest.GetParagraphText(t.GetRow(0).GetCell(0).GetContent().GetElement(0));
		}), ['Anna', 'Bo'], 'table cells');

		const footnotes = [];
		merged.Content.forEach(function (element) {
			element.IsParagraph() && element.CheckRunContent(function (run) {
				run.Content.forEach(function (item) {
					if (para_FootnoteReference === item.Type)
						footnotes.push(AscTest.GetParagraphText(item.GetFootnote().GetElement(0)));
				});
			});
		});
		assert.deepEqual(footnotes, ['Ishøj', 'Vallensbæk'], 'footnotes');

		const headers = merged.Content.filter(function (element) {
			return element.IsParagraph() && element.Get_SectionPr();
		}).map(function (element) {
			return AscTest.GetParagraphText(element.Get_SectionPr().Get_Header_Default().GetContent().GetElement(0));
		});
		assert.deepEqual(headers, ['Anna', 'Bo'], 'headers of the letters');
		assert.strictEqual(AscTest.GetParagraphText(merged.SectPr.Get_Header_Default().GetContent().GetElement(0)), 'Bo',
			'header of the final section');
	});

	// The footnotes of a letter, as texts
	function footnotes(merged)
	{
		const result = [];
		merged.Content.forEach(function (element) {
			element.IsParagraph() && element.CheckRunContent(function (run) {
				run.Content.forEach(function (item) {
					if (para_FootnoteReference === item.Type)
						result.push(AscTest.GetParagraphText(item.GetFootnote().GetElement(0)));
				});
			});
		});
		return result;
	}

	QUnit.test('fills a footnote whose reference follows a field in the same run', function (assert) {
		const paragraph = newTemplate();
		const footnote = logicDocument.Footnotes.CreateFootnote();
		addComplexField(footnote.GetElement(0), 'City');

		const chars = fieldChars();
		addRun(paragraph, [chars.begin, { instr : ' MERGEFIELD Name ' }, chars.separate, '«Name»', chars.end,
			new AscWord.CRunFootnoteReference(footnote)]);

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Anna', 'Bo']);
		assert.deepEqual(footnotes(merged), ['Ishøj', 'Vallensbæk']);
	});

	QUnit.test('a field nested in the code of another field becomes code', function (assert) {
		const paragraph = newTemplate();
		const outer = fieldChars();
		const inner = fieldChars();
		addRun(paragraph, [outer.begin, { instr : ' IF ' }, inner.begin, { instr : ' MERGEFIELD Name ' }, inner.separate,
			'«Name»', inner.end, { instr : ' = "Anna" "yes" "no" ' }, outer.separate, 'no', outer.end]);

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		assert.strictEqual(AscTest.GetParagraphText(letter), 'no', 'the result of the outer field is kept');

		letter.ProcessComplexFields();
		const begins = [];
		letter.CheckRunContent(function (run) {
			run.Content.forEach(function (item) {
				if (para_FieldChar === item.Type && item.IsBegin())
					begins.push(item);
			});
		});
		assert.strictEqual(begins.length, 1, 'only the outer field is left');
		assert.strictEqual(begins[0].GetComplexField().GetInstructionLine().replace(/\s+/g, ' ').trim(),
			'IF Anna = "Anna" "yes" "no"', 'the value is part of its code');
	});

	QUnit.test('a field named as a property of every object is empty without a value', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'constructor');
		addComplexField(paragraph, 'toString');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Hello ', 'Hello ']);
	});

	QUnit.test('simple fields named as a property of every object', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		let error = null;
		try
		{
			addSimpleField(paragraph, 'constructor');
			addSimpleField(paragraph, 'toString');
		}
		catch (e)
		{
			error = String(e);
		}
		assert.strictEqual(error, null, 'the fields can be registered');

		// Two letters: the copied fields are registered again for each letter
		logicDocument.MailMergeMap = [{ Name : 'Anna', toString : 'own value' }, { Name : 'Bo', toString : 'second' }];
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Hello own value', 'Hello second'],
			'only own values are used');
		assert.strictEqual(logicDocument.Get_MailMergeFieldValue(0, 'constructor'), undefined, 'no inherited value');
	});

	QUnit.test('a recipient column named as a property of every object keeps its name', function (assert) {
		newTemplate();
		// The list is read by the API, which these tests have only in part
		editor.sync_HighlightMailMergeFields = function () {};
		editor.sync_StartMailMerge = function () {};
		Asc.asc_docs_api.prototype.asc_StartMailMergeByList.call({ WordControl : { m_oLogicDocument : logicDocument } },
			[['Name', 'constructor', '__proto__'], ['Anna', 'x', 'p']]);
		assert.deepEqual(logicDocument.Get_MailMergeFieldsNameList(), ['Name', 'constructor', '__proto__']);
		assert.strictEqual(logicDocument.Get_MailMergeFieldValue(0, '__proto__'), 'p', 'the value of the column __proto__');
	});

	QUnit.test('other mail merge fields keep their result when they are updated', function (assert) {
		const codes = {
			' IF "M" = "M" "Dear Mr." "Dear Ms." ' : AscWord.fieldtype_IF,
			' NEXT '                                : AscWord.fieldtype_NEXT,
			' NEXTIF "a" = "b" '                    : AscWord.fieldtype_NEXTIF,
			' SKIPIF "a" = "a" '                    : AscWord.fieldtype_SKIPIF,
			' MERGEREC '                            : AscWord.fieldtype_MERGEREC,
			' MERGESEQ '                            : AscWord.fieldtype_MERGESEQ,
			' FILLIN "Your name?" '                 : AscWord.fieldtype_FILLIN,
			' ASK Name "Your name?" '               : AscWord.fieldtype_ASK
		};
		Object.keys(codes).forEach(function (code) {
			const paragraph = newTemplate();
			const chars = fieldChars();
			addRun(paragraph, [chars.begin, { instr : code }, chars.separate, 'result', chars.end]);
			AscTest.Recalculate();

			const field = chars.begin.GetComplexField();
			assert.strictEqual(field.GetInstruction().GetType(), codes[code], code.trim() + ': its own type, not a cross-reference');
			const before = AscTest.GetParagraphText(paragraph);
			field.Update(false, false);
			assert.strictEqual(AscTest.GetParagraphText(paragraph), before, code.trim() + ': the same result after updating');
			assert.strictEqual(field.GetInstruction().ToString(), code, code.trim() + ': written back as it was read');
		});
	});

	// Saves the document in the binary format and opens it again, as saving and reopening a file does
	function saveAndReopen()
	{
		const api = logicDocument.DrawingDocument.m_oWordControl.m_oApi;
		if (!api.macros)
			api.macros = { GetData : function () { return null; } };
		const data = new AscCommonWord.BinaryFileWriter(logicDocument).Write();
		new AscCommonWord.BinaryFileReader(logicDocument, {}).Read(data);
	}

	// The simple fields of the document's paragraphs
	function simpleFields()
	{
		const fields = [];
		logicDocument.Content.forEach(function (element) {
			if (element.IsParagraph())
				element.Content.forEach(function (item) { if (item instanceof AscCommonWord.ParaField) fields.push(item); });
		});
		return fields;
	}

	QUnit.test('simple fields keep their code and result when saved and reopened', function (assert) {
		const cases = [
			[' IF 1 = 1 "" "No" ', AscWord.fieldtype_IF, 'an empty true branch'],
			[' IF "A" = "B" "Yes" "" ', AscWord.fieldtype_IF, 'an empty false branch'],
			[' IF "" = "A" "Yes" "No" ', AscWord.fieldtype_IF, 'an empty operand'],
			[' IF "O\\"Neil" = "A" "Yes" "No" ', AscWord.fieldtype_IF, 'a quotation mark'],
			[' NEXT ', AscWord.fieldtype_NEXT],
			[' NEXTIF "a" = "b" ', AscWord.fieldtype_NEXTIF],
			[' SKIPIF "a" = "a" ', AscWord.fieldtype_SKIPIF],
			[' MERGEREC ', AscWord.fieldtype_MERGEREC],
			[' MERGESEQ ', AscWord.fieldtype_MERGESEQ],
			[' FILLIN "Cost\\Unit?" ', AscWord.fieldtype_FILLIN, 'a backslash'],
			[' ASK Who "Cost\\Unit?" ', AscWord.fieldtype_ASK, 'a backslash'],
			[' MERGEFIELD "Cost\\Unit" \\* Upper ', AscWord.fieldtype_MERGEFIELD, 'a backslash']
		];
		const paragraph = newTemplate();
		const expected = cases.map(function (item) {
			const parser = new CFieldInstructionParser();
			const field = new AscCommonWord.ParaField(AscWord.fieldtype_UNKNOWN);
			parser.InitParaFieldArguments(parser.GetInstructionClass(item[0]).Type, item[0], field);
			const run = AscTest.CreateRun();
			run.AddText('result');
			field.Add_ToContent(0, run);
			paragraph.AddToContent(paragraph.Content.length - 1, field);
			return { type : field.FieldType, args : field.Arguments.slice() };
		});

		[1, 2].forEach(function (cycle) {
			saveAndReopen();
			const fields = simpleFields();
			assert.strictEqual(fields.length, cases.length, 'cycle ' + cycle + ': all fields are there');
			cases.forEach(function (item, index) {
				const field = fields[index];
				const name = 'cycle ' + cycle + ', ' + item[0].trim() + (item[2] ? ' (' + item[2] + ')' : '');
				assert.strictEqual(field && field.FieldType, item[1], name + ': type');
				assert.deepEqual(field && field.Arguments, expected[index].args, name + ': arguments');
				assert.strictEqual(field && field.GetValue(), 'result', name + ': result');
			});
		});

		logicDocument.MailMergeMap = [{ 'Cost\\Unit' : 'abc' }];
		const merged = logicDocument.Get_MailMergedDocument();
		assert.ok(-1 !== AscTest.GetParagraphText(merged.Content[0]).indexOf('ABC'), 'the merge field still finds its column');
	});

	QUnit.test('a switch directly after a quoted argument stays a switch when saved and reopened', function (assert) {
		const cases = [
			[' HYPERLINK "https://example.org/a"\\o "tip" ', AscWord.fieldtype_HYPERLINK, function (instruction) {
				return instruction.GetLink() + ' | ' + instruction.GetToolTip();
			}, 'https://example.org/a | tip'],
			[' REF "Bookmark"\\h ', AscWord.fieldtype_REF, function (instruction) {
				return instruction.GetBookmarkName() + ' | ' + instruction.GetHyperlink();
			}, 'Bookmark | true'],
			[' MERGEFIELD "Cost"\\* Upper ', AscWord.fieldtype_MERGEFIELD, function (instruction) {
				return instruction.GetName() + ' | ' + instruction.TextFormat;
			}, 'Cost | Upper'],
			// A no-break space does not end an argument, so the path is not quoted and its last backslash stays
			[' HYPERLINK C:\\a\u00a0b\\ \\o "tip" ', AscWord.fieldtype_HYPERLINK, function (instruction) {
				return instruction.GetLink() + ' | ' + instruction.GetToolTip();
			}, 'C:\\a\u00a0b\\ | tip']
		];
		const paragraph = newTemplate();
		cases.forEach(function (item) {
			const parser = new CFieldInstructionParser();
			const field = new AscCommonWord.ParaField(AscWord.fieldtype_UNKNOWN);
			parser.InitParaFieldArguments(parser.GetInstructionClass(item[0]).Type, item[0], field);
			const run = AscTest.CreateRun();
			run.AddText('result');
			field.Add_ToContent(0, run);
			paragraph.AddToContent(paragraph.Content.length - 1, field);
		});

		[1, 2].forEach(function (cycle) {
			saveAndReopen();
			const fields = simpleFields();
			cases.forEach(function (item, index) {
				const field = fields[index];
				const name = 'cycle ' + cycle + ', ' + item[0].trim();
				assert.strictEqual(field && field.FieldType, item[1], name + ': type');
				assert.strictEqual(field && item[2](field.GetInstruction()), item[3], name + ': read as before');
			});
		});

		logicDocument.MailMergeMap = [{ 'Cost' : 'abc' }];
		const merged = logicDocument.Get_MailMergedDocument();
		assert.ok(-1 !== AscTest.GetParagraphText(merged.Content[0]).indexOf('ABC'), 'the merge field still finds its column and its switch');
	});

	QUnit.test('a field in the result of a merge field', function (assert) {
		const paragraph = newTemplate();
		const merge = fieldChars();
		const page = fieldChars();
		addRun(paragraph, [merge.begin, { instr : ' MERGEFIELD Name ' }, merge.separate, page.begin, { instr : ' PAGE ' },
			page.separate, '1', page.end, merge.end]);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(AscTest.GetParagraphText(paragraph), '1', 'the preview leaves such a result as it is');
		logicDocument.EndPreview_MailMergeResult();

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Anna', 'Bo'], 'the merge replaces the whole result');
	});

	QUnit.test('a value 0 stays in the recipient list', function (assert) {
		newTemplate();
		editor.sync_HighlightMailMergeFields = function () {};
		editor.sync_StartMailMerge = function () {};
		Asc.asc_docs_api.prototype.asc_StartMailMergeByList.call({ WordControl : { m_oLogicDocument : logicDocument } },
			[['Amount'], [0], ['0']]);
		assert.deepEqual(logicDocument.Get_MailMergeReceptionsList(), [['Amount'], [0], ['0']]);
	});
});
