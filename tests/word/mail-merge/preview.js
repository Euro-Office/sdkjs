// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();
	const records = [{ Name : 'Anna' }, { Name : 'Bo' }];

	// The preview reports to the interface, which these tests do not have
	editor.sync_PreviewMailMergeResult = function () {};
	editor.sync_EndPreviewMailMergeResult = function () {};

	// Adds a run to the paragraph. Its items are text, {instr : '...'} for field code and field chars.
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

	function newTemplate()
	{
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		logicDocument.MailMergeMap = records;
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		return paragraph;
	}

	function text(paragraph)
	{
		return AscTest.GetParagraphText(paragraph);
	}

	// The runs of a paragraph as text, with | between them, to see that the structure comes back
	function runs(paragraph)
	{
		return paragraph.Content.map(function (run) {
			return run.Content.map(function (item) {
				return para_Text === item.Type || para_Space === item.Type ? String.fromCodePoint(item.Value) : '<' + item.Type + '>';
			}).join('');
		}).join('|');
	}

	QUnit.module('Preview_MailMergeResult: complex merge fields');

	QUnit.test('shows each record and restores the template', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'Name');
		const template = runs(paragraph);
		const historyIndex = AscCommon.History.Index;

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(text(paragraph), 'Hello Anna', 'first record');
		logicDocument.Preview_MailMergeResult(1);
		assert.strictEqual(text(paragraph), 'Hello Bo', 'second record');

		const valueRun = paragraph.Content.find(function (run) { return 'Bo' === run.GetText(); });
		assert.strictEqual(valueRun && valueRun.Get_CompiledPr(false).Bold, true, 'the formatting of the result');

		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back, run by run');
		assert.strictEqual(AscCommon.History.Index, historyIndex, 'the preview adds nothing to the history');
	});

	QUnit.test('a field that shares its run with other text', function (assert) {
		const paragraph = newTemplate();
		const chars = fieldChars();
		addRun(paragraph, ['Hello ', chars.begin, { instr : ' MERGEFIELD Name ' }, chars.separate, '«Name»', chars.end, '!']);
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(text(paragraph), 'Hello Anna!');
		logicDocument.Preview_MailMergeResult(1);
		assert.strictEqual(text(paragraph), 'Hello Bo!');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template);
	});

	QUnit.test('simple and complex fields, and the header', function (assert) {
		const paragraph = newTemplate();
		const field = new AscCommonWord.ParaField(AscWord.fieldtype_MERGEFIELD, ['Name'], []);
		const fieldRun = AscTest.CreateRun();
		fieldRun.AddText('«Name»');
		field.Add_ToContent(0, fieldRun);
		logicDocument.Register_Field(field);
		paragraph.AddToContent(paragraph.Content.length - 1, field);
		addRun(paragraph, [' / ']);
		addComplexField(paragraph, 'Name');

		const header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0);
		addComplexField(header, 'Name');

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(text(paragraph), 'Anna / Anna', 'body');
		assert.strictEqual(text(header), 'Anna', 'header');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(text(paragraph), '«Name» / «Name»');
		assert.strictEqual(text(header), '«Name»');
	});

	QUnit.test('a field in the code of another field is not shown', function (assert) {
		const paragraph = newTemplate();
		const outer = fieldChars();
		const inner = fieldChars();
		addRun(paragraph, [outer.begin, { instr : ' IF ' }, inner.begin, { instr : ' MERGEFIELD Name ' }, inner.separate,
			'«Name»', inner.end, { instr : ' = "Anna" "yes" "no" ' }, outer.separate, 'no', outer.end]);
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(runs(paragraph), template);
		logicDocument.EndPreview_MailMergeResult();
	});

	// The widths of the merge field highlights drawn for the paragraph
	function highlights(paragraph)
	{
		AscTest.Recalculate();
		const graphics = new AscCommon.CGraphicsBase();
		const widths = [];
		graphics.drawMailMergeField = function (x, y, w) { widths.push(w); };
		paragraph.Draw(0, graphics);
		return widths;
	}

	QUnit.test('highlights complex merge fields like simple ones', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Hello ']);
		addComplexField(paragraph, 'Name');

		logicDocument.MailMergeFieldsHighlight = false;
		assert.strictEqual(highlights(paragraph).length, 0, 'not highlighted when it is turned off');

		logicDocument.MailMergeFieldsHighlight = true;
		const widths = highlights(paragraph);
		logicDocument.MailMergeFieldsHighlight = false;
		assert.ok(widths.length > 0 && widths.every(function (w) { return w > 0; }), 'the result is highlighted');
	});

	QUnit.test('does not highlight other complex fields', function (assert) {
		const paragraph = newTemplate();
		const chars = fieldChars();
		addRun(paragraph, [chars.begin, { instr : ' PAGE ' }, chars.separate, '1', chars.end]);

		logicDocument.MailMergeFieldsHighlight = true;
		const widths = highlights(paragraph);
		logicDocument.MailMergeFieldsHighlight = false;
		assert.strictEqual(widths.length, 0);
	});
});
