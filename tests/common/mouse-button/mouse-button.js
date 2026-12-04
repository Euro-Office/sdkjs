/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

// AscCommon.getMouseButton (common/Drawings/WorkEvents.js)
$(function () {
	const browser = AscCommon.AscBrowser;

	function button(isMac, e) {
		const wasMac = browser.isMacOs;
		browser.isMacOs = isMac;
		try {
			return AscCommon.getMouseButton(e);
		} finally {
			browser.isMacOs = wasMac;
		}
	}

	QUnit.module("getMouseButton");

	QUnit.test("Control+click is a right click on macOS", function (assert) {
		assert.strictEqual(button(true, {type: "mousedown", button: 0, ctrlKey: true}), 2);
		assert.strictEqual(button(true, {type: "mouseup", button: 0, ctrlKey: true}), 2);
		assert.strictEqual(button(true, {type: "pointerdown", button: 0, ctrlKey: true}), 2);
	});

	QUnit.test("Other clicks keep their button", function (assert) {
		// other systems: Ctrl+click selects
		assert.strictEqual(button(false, {type: "mousedown", button: 0, ctrlKey: true}), 0);
		// Cmd+click and Cmd+Control+click on macOS
		assert.strictEqual(button(true, {type: "mousedown", button: 0, metaKey: true}), 0);
		assert.strictEqual(button(true, {type: "mousedown", button: 0, ctrlKey: true, metaKey: true}), 0);
		// plain clicks, moves with Control held
		assert.strictEqual(button(true, {type: "mousedown", button: 0}), 0);
		assert.strictEqual(button(true, {type: "mousedown", button: 2}), 2);
		assert.strictEqual(button(true, {type: "mousemove", button: 0, ctrlKey: true}), 0);
	});
});
