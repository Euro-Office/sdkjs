// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();
	const styles = logicDocument.GetStyles();

	function names(styleManager)
	{
		return Object.keys(styleManager.Style).map(function (id) { return styleManager.Style[id].GetName(); }).sort();
	}

	QUnit.module('CStyles.Copy');

	QUnit.test('copies each style once', function (assert) {
		AscTest.CreateParagraphStyle('Letter');
		const copy = styles.Copy();
		assert.deepEqual(names(copy), names(styles), 'the default styles are not added a second time');
		assert.strictEqual(copy.Style[copy.GetDefaultParagraph()].GetName(), 'Normal', 'the default paragraph style is one of the copied styles');
	});

	QUnit.test('keeps a default style the source lacks', function (assert) {
		const id = styles.GetDefaultHeading(0);
		const heading = styles.Style[id];
		delete styles.Style[id];
		const copy = styles.Copy();
		styles.Style[id] = heading;

		const copied = copy.Style[copy.GetDefaultHeading(0)];
		assert.ok(copied, 'the copy has its own heading 1');
		assert.ok(copy.Style[copied.GetBasedOn()], 'and it is based on a style that exists in the copy');
	});
});
