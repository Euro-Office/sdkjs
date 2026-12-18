/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// CPDFDoc.EditPage is called by asc_EditPage, the ReplacePageContent plugin
// method and ApiPage.RecognizeContent. Each needs EditPage itself to load fonts
// and images and then finish the action (FinalizeAction, repaint, canSave).
// The test loads the real EditPage out of pdf/src/document.js and runs it
// against a mock document with no drawings and one embedded image.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');

function loadEditPage(env) {
	const src = fs.readFileSync(path.resolve(__dirname, '../src/document.js'), 'utf8');
	const start = src.indexOf('CPDFDoc.prototype.EditPage = function');
	const end = src.indexOf('CPDFDoc.prototype.InsertContent2', start);
	assert.ok(start !== -1 && end !== -1, 'EditPage not found in document.js');
	const body = src.slice(start, end).replace('CPDFDoc.prototype.EditPage = ', '').trim().replace(/;$/, '');
	const names = Object.keys(env);
	return new Function(...names, 'return (' + body + ');')(...names.map((n) => env[n]));
}

function setup(images) {
	const calls = [];
	let pendingUpload = null;
	const editor = {
		canSave: true,
		embeddedFontsMap: {},
		getShapeSerializeType: () => 'xml',
		pre_Paste(_fonts, urls, cb) {
			calls.push(['pre_Paste', Object.values(urls)]);
			cb();
		},
	};
	const AscCommon = {
		History: { Add() {} },
		XmlParserContext: function() {
			this.imageMap = images;
			this.addTableStyle = () => {};
		},
		CBuilderImages: function() {},
		sendImgUrls(_api, _list, cb) { pendingUpload = cb; },
		GetObjectsForImageDownload: () => ({ aBuilderImagesByUrl: [] }),
		ResetNewUrls() {},
		g_oDocumentUrls: { imagePath2Local: (p) => p },
	};
	const EditPage = loadEditPage({
		Asc: { editor },
		AscCommon,
		AscFonts: { CFont: function() {} },
		AscFormat: {},
		AscPDF: {},
		CChangesEmbedFontsMap: function() {},
	});
	const doc = {
		Viewer: {
			pagesInfo: { pages: [{}] },
			file: {
				pages: [{ originIndex: 0 }],
				nativeFile: { changeImageUrl() {} },
				removeSelection() { calls.push(['removeSelection']); },
			},
			paint(cb) { calls.push(['paint']); cb(); },
			thumbnails: { _repaintPage() {} },
		},
		BlurActiveObject() {},
		GetDrawingDocument() {},
		GetPageInfo: () => ({ SetRecognized() {} }),
		GetTableStyles() {},
		TableStylesIdMap: {},
		FinalizeAction() { calls.push(['FinalizeAction']); },
	};
	return {
		editor,
		calls,
		run: () => EditPage.call(doc, 0, []),
		finishUpload: (data) => pendingUpload(data),
	};
}

test('EditPage loads fonts and finishes the action itself (plugin and builder callers)', () => {
	const t = setup({});
	assert.strictEqual(t.run(), true, 'ReplacePageContent returns the EditPage result, plugins expect true');
	assert.deepStrictEqual(t.calls.map((c) => c[0]), ['pre_Paste', 'FinalizeAction', 'removeSelection', 'paint']);
	assert.strictEqual(t.editor.canSave, true, 'canSave stays false and blocks saving');
});

test('EditPage loads fonts and images only after embedded images are uploaded', () => {
	const t = setup({ 'data:image/png;base64,AA': [{ blipFill: {}, drawing: {} }] });
	t.run();
	assert.deepStrictEqual(t.calls, [], 'pre_Paste ran before the image upload finished');
	assert.strictEqual(t.editor.canSave, false);

	t.finishUpload([{ url: 'https://ds/media/image1.png', path: 'media/image1.png' }]);
	assert.deepStrictEqual(t.calls[0], ['pre_Paste', ['https://ds/media/image1.png']]);
	assert.strictEqual(t.editor.canSave, true);
});
