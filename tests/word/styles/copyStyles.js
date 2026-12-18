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
});
