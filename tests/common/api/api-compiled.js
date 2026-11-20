/*
 * SPDX-License-Identifier: AGPL-3.0-only
 * SPDX-FileCopyrightText: Euro-Office contributors
 */

// Smoke test for the built "all" chunk (sdk-all.js) of a single editor module,
// loaded directly from deploy/ alongside sdk-all-min.js — the same load order
// editorscommon.js uses at runtime (min bootstraps, then loads all).
//
// This exists because develop/sdkjs/{module}/scripts.js under COMPILED=1 only
// ever references sdk-all-min.js (mirrors the legacy Gruntfile's writeScripts()
// exactly), so api.html/api-cell.html/api-slide.html/api-visio.html running
// against that manifest never exercise sdk-all.js at all — a bad concat order
// or dropped file specific to one editor's "all" chunk (something touching
// AscWord/AscCommonExcel/AscCommonSlide/AscVisio) can ship undetected.
//
// window.SDK_COMPILED_NAMESPACE (set by the including *-compiled.html file)
// names the editor-specific global this module's "all" chunk is expected to
// define — asserting only that it exists and is non-empty is intentionally
// minimal: this is a load/concat-order smoke test, not an API test suite.
$(function () {

	QUnit.module("Test built 'all' chunk (COMPILED=1 smoke test) for " + window.SDK_COMPILED_NAMESPACE);

	QUnit.test("Editor-specific namespace is defined and non-empty after loading sdk-all-min.js + sdk-all.js", function (assert)
	{
		const ns = window[window.SDK_COMPILED_NAMESPACE];
		assert.ok(ns, window.SDK_COMPILED_NAMESPACE + " is defined on window");
		assert.ok(Object.keys(ns || {}).length > 0, window.SDK_COMPILED_NAMESPACE + " is non-empty");
	});
});
