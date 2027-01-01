// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();
	const styles = logicDocument.GetStyles();

	function names(styleManager)
	{
		return Object.keys(styleManager.Style).map(function (id) { return styleManager.Style[id].GetName(true); }).sort();
	}

	// Runs the copy while the source misses the given default styles, as an imported document can
	function copyWithout(styleIds)
	{
		const removed = styleIds.map(function (id) { const style = styles.Style[id]; delete styles.Style[id]; return [id, style]; });
		const copy = styles.Copy();
		removed.forEach(function (entry) { styles.Style[entry[0]] = entry[1]; });
		return copy;
	}

	QUnit.module('CStyles.Copy');

	QUnit.test('copies each style once', function (assert) {
		AscTest.CreateParagraphStyle('Letter');
		const copy = styles.Copy();
		assert.deepEqual(names(copy), names(styles), 'the default styles are not added a second time');
		assert.strictEqual(copy.GetDefaultParagraph(), styles.GetDefaultParagraph(), 'the default paragraph style is the copied Normal');
	});

	QUnit.test('a copied style keeps its linked style and whether it is custom', function (assert) {
		const letter = AscTest.CreateParagraphStyle('Linked letter');
		const letterChar = AscTest.CreateRunStyle('Linked letter Char');
		letter.SetLink(letterChar.GetId());
		letterChar.SetLink(letter.GetId());
		letter.SetCustom(true);
		const copy = styles.Copy();

		assert.strictEqual(copy.Style[letter.GetId()].GetLink(), letterChar.GetId(), 'the paragraph style is linked to the character style');
		assert.strictEqual(copy.Style[letterChar.GetId()].GetLink(), letter.GetId(), 'and the other way round');
		assert.true(copy.Style[letter.GetId()].IsCustom(), 'a custom style stays custom');

		const heading = copy.Style[copy.GetDefaultHeading(0)];
		assert.strictEqual(copy.Style[heading.GetLink()]?.GetName(), 'Heading 1 Char', 'a default style is still linked');
		assert.false(heading.IsCustom(), 'and does not become custom');
	});

	QUnit.test('a default style the source lacks refers to the copied styles', function (assert) {
		const headingId = styles.GetDefaultHeading(0);
		const copy = copyWithout([headingId]);
		const kept = copy.Style[copy.GetDefaultHeading(0)];

		assert.ok(kept, 'the copy has its own Heading 1');
		assert.strictEqual(kept.GetBasedOn(), styles.GetDefaultParagraph(), 'BasedOn points to the copied Normal');
		['GetBasedOn', 'GetNext', 'GetLink'].forEach(function (getter) {
			const id = kept[getter]();
			assert.ok(!id || styles.Style[id], getter + ' points to a style of the source, not to a removed default');
		});
	});

	QUnit.test('the Link and Next of a kept default style are remapped too', function (assert) {
		// A fresh Heading 1 is linked to Heading 1 Char and followed by Normal. Keep the character
		// style in the source and leave out the heading, so both references have to be remapped.
		const headingId = styles.GetDefaultHeading(0);
		const fresh = new styles.constructor().Style;
		const freshHeading = Object.values(fresh).find(function (style) { return style.GetName(true) === 'heading1'; });
		const linkName = fresh[freshHeading.GetLink()] && fresh[freshHeading.GetLink()].GetName();
		let linkId = linkName && styles.GetStyleIdByName(linkName);
		if (linkName && !linkId)
			linkId = AscTest.CreateRunStyle(linkName).GetId();

		const copy = copyWithout([headingId]);
		const kept = copy.Style[copy.GetDefaultHeading(0)];
		assert.ok(linkName, 'the fresh Heading 1 has a linked style');
		assert.strictEqual(kept.GetLink(), linkId, 'Link points to the copied ' + linkName);
		assert.strictEqual(kept.GetNext(), styles.GetDefaultParagraph(), 'Next points to the copied Normal');
	});

	QUnit.test('names are compared without case and spaces', function (assert) {
		const normal = styles.Style[styles.GetDefaultParagraph()];
		const name = normal.Name;
		normal.Name = 'normal';
		const copy = styles.Copy();
		normal.Name = name;

		assert.deepEqual(names(copy), names(styles), 'a source style named "normal" replaces the fresh "Normal"');
	});

	QUnit.test('a style named like an object property', function (assert) {
		const style = AscTest.CreateParagraphStyle('constructor');
		const copy = styles.Copy();
		assert.ok(copy.Style[style.GetId()], 'is copied');
		assert.strictEqual(names(copy).filter(function (name) { return name === 'constructor'; }).length, 1, 'once');
	});

	QUnit.module('Styles copied from a compared document');

	// A document to compare with, and functions to add styles to it
	function createRevised()
	{
		const revised = new AscWord.CDocument(AscTest.Editor.WordControl.m_oDrawingDocument, false);
		return {
			comparison: new AscCommonWord.CDocumentComparison(logicDocument, revised, new AscCommonWord.ComparisonOptions()),
			add: function (name, type) { const style = new AscWord.CStyle(name, null, null, type); revised.GetStyles().Add(style); return style; },
			link: function (style1, style2) { style1.SetLink(style2.GetId()); style2.SetLink(style1.GetId()); }
		};
	}

	function setSpacingAfter(style, value)
	{
		const paraPr = new AscWord.CParaPr();
		paraPr.Spacing.After = value;
		style.SetParaPr(paraPr);
	}

	QUnit.test('linked styles are linked to each other, not to the styles of the other document', function (assert) {
		const {comparison, add, link} = createRevised();
		const letter = add('Compared letter', styletype_Paragraph);
		const letterChar = add('Compared letter Char', styletype_Character);
		const note = add('Compared note', styletype_Paragraph);
		const noteChar = add('Compared note Char', styletype_Character);
		const plain = add('Compared plain', styletype_Paragraph);
		link(letter, letterChar);
		link(note, noteChar);
		// this document has a character style with that name already
		const ownChar = AscTest.CreateRunStyle('Compared note Char');

		const copied = styles.Get(comparison.copyStyle(letter));
		const copiedChar = styles.Get(comparison.copyStyle(letterChar));
		assert.notStrictEqual(copied.GetId(), letter.GetId(), 'the copy has an id of its own');
		assert.strictEqual(copied.GetLink(), copiedChar.GetId(), 'the paragraph style is linked to the copied character style');
		assert.strictEqual(copiedChar.GetLink(), copied.GetId(), 'and the other way round');
		assert.strictEqual(styles.Get(comparison.copyStyle(note)).GetLink(), ownChar.GetId(), 'or to the style with the same name');
		assert.strictEqual(styles.Get(comparison.copyStyle(plain)).GetLink(), null, 'a style without a link stays without one');
	});

	QUnit.test('a style that this document has already does not change through a link', function (assert) {
		const {comparison, add, link} = createRevised();
		const quote = AscTest.CreateParagraphStyle('Compared quote');
		setSpacingAfter(quote, 15);
		const revisedQuote = add('Compared quote', styletype_Paragraph);
		setSpacingAfter(revisedQuote, 40);
		const quoteChar = add('Compared quote Char', styletype_Character);
		link(revisedQuote, quoteChar);

		// only the character style is used in the other document
		const copied = styles.Get(comparison.copyStyle(quoteChar));
		assert.strictEqual(copied.GetLink(), quote.GetId(), 'the copy is linked to the style of this document');
		assert.strictEqual(quote.ParaPr.Spacing.After, 15, 'which keeps its formatting');

		// a paragraph uses it too, so the change is shown as before
		assert.strictEqual(comparison.copyStyle(revisedQuote), quote.GetId(), 'a style in use is the one with the same name');
		assert.strictEqual(quote.ParaPr.Spacing.After, 40, 'and gets the formatting of the other document');
	});

	QUnit.test('a style is not linked to one of another type with the same name', function (assert) {
		const {comparison, add, link} = createRevised();
		const own = AscTest.CreateParagraphStyle('Compared title Char');
		setSpacingAfter(own, 15);
		const title = add('Compared title', styletype_Paragraph);
		link(title, add('Compared title Char', styletype_Character));

		assert.strictEqual(styles.Get(comparison.copyStyle(title)).GetLink(), null, 'the copy has no link');
		assert.strictEqual(own.ParaPr.Spacing.After, 15, 'and the other style keeps its formatting');
	});
});
