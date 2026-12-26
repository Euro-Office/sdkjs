// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	function parse(line)
	{
		return new CFieldInstructionParser().GetInstructionClass(line);
	}

	// A simple merge field as it is read from a file: the switches are kept as the rest of the instruction
	function addSimpleField(paragraph, instructionLine)
	{
		const field = new AscCommonWord.ParaField(AscWord.fieldtype_UNKNOWN);
		new CFieldInstructionParser().InitParaFieldArguments(AscWord.fieldtype_MERGEFIELD, instructionLine, field);
		const run = AscTest.CreateRun();
		run.AddText('«' + field.Get_Argument(0) + '»');
		field.Add_ToContent(0, run);
		logicDocument.Register_Field(field);
		paragraph.AddToContent(paragraph.Content.length - 1, field);
		return field;
	}

	function addComplexField(paragraph, instructionLine)
	{
		const run = AscTest.CreateRun();
		const chars = [fldchartype_Begin, fldchartype_Separate, fldchartype_End].map(function (type) {
			return new ParaFieldChar(type, logicDocument);
		});
		run.AddToContent(-1, chars[0]);
		run.AddInstrText(instructionLine);
		run.AddToContent(-1, chars[1]);
		run.AddText('«value»');
		run.AddToContent(-1, chars[2]);
		chars.forEach(function (char) { char.SetRun(run); });
		paragraph.AddToContent(paragraph.Content.length - 1, run);
	}

	function newTemplate(records)
	{
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		logicDocument.MailMergeMap = records;
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		return paragraph;
	}

	function letters(merged)
	{
		return merged.Content.filter(function (element, index) {
			return element.IsParagraph() && !element.Get_SectionPr() && index < merged.Content.length - 1;
		}).map(AscTest.GetParagraphText);
	}

	QUnit.module('MERGEFIELD switches');

	QUnit.test('the parser reads \\b, \\f and \\*', function (assert) {
		const instruction = parse(' MERGEFIELD Name \\b "Dear " \\f " (customer)" \\* Upper \\* MERGEFORMAT ');
		assert.strictEqual(instruction.GetName(), 'Name');
		assert.strictEqual(instruction.TextBefore, 'Dear ');
		assert.strictEqual(instruction.TextAfter, ' (customer)');
		assert.strictEqual(instruction.TextFormat, 'Upper');
		assert.ok(instruction.isMergeFormat(), 'MERGEFORMAT is still read');

		const noSpace = parse(' MERGEFIELD Name \\b"Dear " ');
		assert.strictEqual(noSpace.TextBefore, 'Dear ', 'a quoted text right after the switch');
	});

	QUnit.test('the merged text', function (assert) {
		const text = function (line, value) { return parse(line).GetMergedText(value); };
		assert.strictEqual(text(' MERGEFIELD Name \\b "Dear " \\f "!" ', 'anna'), 'Dear anna!');
		assert.strictEqual(text(' MERGEFIELD Name \\b "Dear " \\f "!" ', ''), '', 'no texts around an empty value');
		assert.strictEqual(text(' MERGEFIELD Name \\b "Dear " ', undefined), '', 'nor around a missing value');
		assert.strictEqual(text(' MERGEFIELD Name \\* Upper ', 'anna smith'), 'ANNA SMITH');
		assert.strictEqual(text(' MERGEFIELD Name \\* Lower ', 'Anna SMITH'), 'anna smith');
		assert.strictEqual(text(' MERGEFIELD Name \\* FirstCap ', 'anna smith'), 'Anna smith');
		assert.strictEqual(text(' MERGEFIELD Name \\* Caps ', 'anna  smith-jensen'), 'Anna  Smith-jensen');
		assert.strictEqual(text(' MERGEFIELD Name \\* caps ', 'anna'), 'Anna', 'the format is not case sensitive');
		assert.strictEqual(text(' MERGEFIELD Name ', 'anna'), 'anna', 'no switches');
	});

	QUnit.test('the switches are written back', function (assert) {
		const line = parse(' MERGEFIELD Name \\b "Dear \\"you\\" " \\f "!" \\* Upper ').ToString();
		const again = parse(line);
		assert.strictEqual(again.TextBefore, 'Dear "you" ');
		assert.strictEqual(again.TextAfter, '!');
		assert.strictEqual(again.TextFormat, 'Upper');
	});

	QUnit.test('the parser reads \\@ and \\#', function (assert) {
		const instruction = parse(' MERGEFIELD Date \\@ "d. MMMM yyyy" \\# "#,##0.00" ');
		assert.strictEqual(instruction.DateFormat, 'd. MMMM yyyy');
		assert.strictEqual(instruction.NumberFormat, '#,##0.00');

		const again = parse(instruction.ToString());
		assert.strictEqual(again.DateFormat, 'd. MMMM yyyy', 'written back');
		assert.strictEqual(again.NumberFormat, '#,##0.00', 'written back');
	});

	QUnit.test('dates with \\@', function (assert) {
		const text = function (line, value, lcid) { return parse(line).GetMergedText(value, lcid); };
		assert.strictEqual(text(' MERGEFIELD D \\@ "dd-MM-yyyy" ', '2026-12-20', 1033), '20-12-2026', 'from an ISO date');
		assert.strictEqual(text(' MERGEFIELD D \\@ "d. MMMM yyyy" ', '2026-12-20', 1030), '20. december 2026', 'names in the field language');
		assert.strictEqual(text(' MERGEFIELD D \\@ "dddd" ', '2026-12-20', 1033), 'Sunday');
		assert.strictEqual(text(' MERGEFIELD D \\@ "MMMM" \\* Upper \\b "in " ', '2026-12-20', 1033), 'in DECEMBER', 'with other switches');
		assert.strictEqual(text(' MERGEFIELD D \\@ "dd-MM-yyyy" ', 'soon', 1033), 'soon', 'a value that is no date stays');
		assert.strictEqual(text(' MERGEFIELD D \\@ "dd-MM-yyyy" \\b "on " ', '', 1033), '', 'an empty value stays empty');
	});

	// The data source is converted in the editor's language, so its values are read in that language
	function inEditorLanguage(lcid, check)
	{
		const editorCulture = AscCommon.g_oDefaultCultureInfo;
		AscCommon.g_oDefaultCultureInfo = AscCommon.g_aCultureInfos[lcid];
		try
		{
			check();
		}
		finally
		{
			AscCommon.g_oDefaultCultureInfo = editorCulture;
		}
	}

	QUnit.test('values are read in the editor language and written in the field language', function (assert) {
		const text = function (line, value, lcid) { return parse(line).GetMergedText(value, lcid); };
		inEditorLanguage(1030, function () {
			assert.strictEqual(text(' MERGEFIELD D \\@ "d. MMMM yyyy" ', '05-12-2026', 1033), '5. December 2026',
				'a Danish date for a field in English');
			assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '1.234,5', 1033), '1,234.50',
				'a Danish number for a field in English');
		});
		inEditorLanguage(1033, function () {
			assert.strictEqual(text(' MERGEFIELD D \\@ "d. MMMM yyyy" ', '12/05/2026', 1030), '5. december 2026',
				'an English date for a field in Danish');
		});
	});

	QUnit.test('numbers with \\#', function (assert) {
		const text = function (line, value, lcid) { return parse(line).GetMergedText(value, lcid); };
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '1234.5', 1033), '1,234.50');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '1234.5', 1030), '1.234,50', 'separators of the field language');
		assert.strictEqual(text(' MERGEFIELD N \\# "0" ', '1234.5', 1033), '1235', 'rounded');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00 kr" ', '1234.5', 1030), '1.234,50 kr', 'with text in the picture');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', 'n/a', 1033), 'n/a', 'a value that is no number stays');
	});

	QUnit.test('a number below 1000 gets no group separator in front', function (assert) {
		const text = function (line, value, lcid) { return parse(line).GetMergedText(value, lcid); };
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '100', 1033), ' 100.00', 'a space for the empty #');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '1', 1033), ' 1.00');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '100', 1030), ' 100,00', 'Danish');
		assert.strictEqual(text(' MERGEFIELD N \\# "#,##0.00" ', '9.996', 1033), ' 10.00', 'rounded up');
		assert.strictEqual(text(' MERGEFIELD N \\# "0,000" ', '1', 1033), '0,001', 'zeros keep their separator');

		const sheetFormat = AscCommon.oNumFormatCache.get('#,##0');
		assert.strictEqual(sheetFormat.formatToWord(1, 15, AscCommon.g_aCultureInfos[1033]), '1', 'sheet formats are not changed');
	});

	QUnit.test('numbers from the data sources, in Danish and English', function (assert) {
		const text = function (line, value, lcid) { return parse(line).GetMergedText(value, lcid); };
		const amount = ' MERGEFIELD N \\# "#,##0.00" ';
		inEditorLanguage(1030, function () {
			assert.strictEqual(text(amount, 1234.5, 1030), '1.234,50', 'a number stays a number');
			assert.strictEqual(text(amount, -1234.5, 1030), '-1.234,50', 'a negative number');
			assert.strictEqual(text(amount, '1234.5', 1030), '1.234,50', 'converted data: a point is the decimal separator');
			assert.strictEqual(text(amount, '1234.500000', 1030), '1.234,50', 'converted CSV data');
			assert.strictEqual(text(amount, '1.234', 1030), ' 1,23', 'converted data with three decimals stays a decimal');
			assert.strictEqual(text(amount, '1.234,5', 1030), '1.234,50', 'Danish text');
			assert.strictEqual(text(amount, '-1.234,5', 1030), '-1.234,50', 'negative Danish text');
			assert.strictEqual(text(' MERGEFIELD N \\# 0 ', '2.5', 1030), '3', 'rounded half up');
		});
		inEditorLanguage(1033, function () {
			assert.strictEqual(text(amount, '1,234.5', 1033), '1,234.50', 'English text');
			assert.strictEqual(text(amount, '-1234.5', 1033), '-1,234.50');
			assert.strictEqual(text(amount, 1234.5, 1033), '1,234.50', 'a number stays a number');
		});
	});

	QUnit.test('the language of the result decides the names and separators', function (assert) {
		const paragraph = newTemplate([{ Date : '2026-12-20' }]);
		const run = AscTest.CreateRun();
		const chars = [fldchartype_Begin, fldchartype_Separate, fldchartype_End].map(function (type) {
			return new ParaFieldChar(type, logicDocument);
		});
		run.AddToContent(-1, chars[0]);
		run.AddInstrText(' MERGEFIELD Date \\@ "d. MMMM yyyy" ');
		run.AddToContent(-1, chars[1]);
		chars[0].SetRun(run);
		chars[1].SetRun(run);
		run.Set_Lang({ Val : 1033 });
		paragraph.AddToContent(paragraph.Content.length - 1, run);

		const result = AscTest.CreateRun();
		result.AddText('«Date»');
		result.AddToContent(-1, chars[2]);
		chars[2].SetRun(result);
		result.Set_Lang({ Val : 1030 });
		paragraph.AddToContent(paragraph.Content.length - 1, result);

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['20. december 2026']);
	});

	QUnit.test('the instruction is written back as it was read', function (assert) {
		const roundTrip = function (line) { return parse(parse(line).ToString()); };
		const named = roundTrip(' MERGEFIELD "Full name" \\b "Dear " \\* Upper \\* MERGEFORMAT ');
		assert.strictEqual(named.GetName(), 'Full name', 'a name with a space');
		assert.strictEqual(named.TextBefore, 'Dear ');
		assert.strictEqual(named.TextFormat, 'Upper');
		assert.ok(named.isMergeFormat(), 'MERGEFORMAT');

		const quoted = roundTrip(' MERGEFIELD Name \\b "Say \\"hi\\" " \\f "C:\\path" ');
		assert.strictEqual(quoted.TextBefore, 'Say "hi" ', 'quotation marks');
		assert.strictEqual(quoted.TextAfter, 'C:\\path', 'a backslash');

		const backslash = roundTrip(' MERGEFIELD Name \\b C:\\tmp\\ \\* Upper \\* MERGEFORMAT ');
		assert.deepEqual([backslash.TextBefore, backslash.TextFormat, backslash.isMergeFormat()], ['C:\\tmp\\', 'Upper', true],
			'a text that ends with a backslash');

		const all = roundTrip(' MERGEFIELD Amount \\@ "d. MMMM yyyy" \\# "#,##0.00" \\b "in " \\f "!" \\* FirstCap ');
		assert.deepEqual([all.DateFormat, all.NumberFormat, all.TextBefore, all.TextAfter, all.TextFormat],
			['d. MMMM yyyy', '#,##0.00', 'in ', '!', 'FirstCap'], 'date, number and text switches together');
	});

	QUnit.module('Get_MailMergedDocument: MERGEFIELD switches');

	QUnit.test('simple fields', function (assert) {
		const paragraph = newTemplate([{ Name : 'anna', City : 'ishøj' }, { Name : 'bo', City : '' }]);
		addSimpleField(paragraph, ' MERGEFIELD Name \\b "Dear " \\* FirstCap ');
		addSimpleField(paragraph, ' MERGEFIELD City \\b ", " \\* Upper ');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear Anna, ISHØJ', 'Dear Bo']);
	});

	QUnit.test('dates and numbers in the merged letters', function (assert) {
		const paragraph = newTemplate([{ Date : '2026-12-20', Amount : '1234.5' }]);
		addComplexField(paragraph, ' MERGEFIELD Date \\@ "dd-MM-yyyy" ');
		const separator = AscTest.CreateRun();
		separator.AddText(' / ');
		paragraph.AddToContent(paragraph.Content.length - 1, separator);
		addSimpleField(paragraph, ' MERGEFIELD Amount \\# "#,##0.00" ');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['20-12-2026 / 1,234.50']);
	});

	QUnit.test('complex fields', function (assert) {
		const paragraph = newTemplate([{ Name : 'anna', City : 'ishøj' }, { Name : 'bo', City : '' }]);
		addComplexField(paragraph, ' MERGEFIELD Name \\b "Dear " \\* FirstCap \\* MERGEFORMAT ');
		addComplexField(paragraph, ' MERGEFIELD City \\f " (city)" \\* Upper ');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear AnnaISHØJ (city)', 'Dear Bo']);
	});

	QUnit.test('the preview in the template shows the switches too', function (assert) {
		const paragraph = newTemplate([{ Name : 'anna' }]);
		const field = addSimpleField(paragraph, ' MERGEFIELD Name \\b "Dear " \\* Upper ');
		field.Map_MailMerge('anna');
		assert.strictEqual(AscTest.GetParagraphText(paragraph), 'Dear ANNA');
	});

	QUnit.test('the preview of complex fields shows the switches too', function (assert) {
		// The preview reports to the interface, which these tests do not have
		editor.sync_PreviewMailMergeResult = function () {};
		editor.sync_EndPreviewMailMergeResult = function () {};

		const paragraph = newTemplate([{ Name : 'anna' }]);
		addComplexField(paragraph, ' MERGEFIELD Name \\b "Dear " \\* Upper ');
		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(AscTest.GetParagraphText(paragraph), 'Dear ANNA');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(AscTest.GetParagraphText(paragraph), '«value»');
	});
});
