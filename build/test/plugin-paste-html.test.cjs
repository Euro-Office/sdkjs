/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// Loads common/apiBase_plugins.js in a vm context with a minimal stand-in DOM
// and checks where the PasteHtml plugin method parses the HTML it gets.

const test   = require('node:test');
const assert = require('node:assert/strict');
const fs     = require('node:fs');
const path   = require('node:path');
const vm     = require('node:vm');

const PLUGINS_JS = path.resolve(__dirname, '..', '..', 'common', 'apiBase_plugins.js');

function makeDocument(name) {
	const doc = { name, children: [] };
	const makeElement = (tag) => {
		const el = {
			tagName: tag, ownerDocument: doc, style: {}, attributes: [], children: [],
			setAttribute(n, v) { this.attributes.push({ name: n, value: String(v) }); },
			getAttribute(n) { const a = this.attributes.find((x) => x.name === n); return a ? a.value : null; },
			appendChild(c) { this.children.push(c); c.parentNode = this; return c; },
			removeChild(c) { this.children.splice(this.children.indexOf(c), 1); return c; },
		};
		if (tag === 'iframe')
			el.contentWindow = { document: makeDocument('frame') };
		return el;
	};
	doc.body = makeElement('body');
	doc.createElement = makeElement;
	doc.getElementsByTagName = () => [];
	doc.open = doc.close = doc.write = () => {};
	doc.getElementById = (id) => {
		const walk = (el) => {
			if (el.id === id)
				return el;
			for (const c of el.children) {
				const found = walk(c);
				if (found)
					return found;
			}
			return null;
		};
		return walk(doc.body);
	};
	return doc;
}

function makeApi() {
	const document = makeDocument('main');
	const context = vm.createContext({ document });
	context.window = vm.runInContext('this', context);
	vm.runInContext(`
		window.AscCommon = {
			baseEditorsApi: function() {},
			c_oEditorId: { Word: 0, Spreadsheet: 1, Presentation: 2 },
			c_oAscClipboardDataFormat: { HtmlElement: 4 },
			g_clipboardBase: { bSaveFormat: true },
		};
		window.Asc = {};
	`, context);
	vm.runInContext(fs.readFileSync(PLUGINS_JS, 'utf8'), context, { filename: PLUGINS_JS });

	const pasted = [];
	const api = new context.AscCommon.baseEditorsApi();
	Object.assign(api, {
		editorId: 1,
		canEdit: () => true,
		asc_getCellInfo: () => null,
		executeGroupActionsStart() {},
		executeGroupActionsEnd() {},
		incrementCounterLongAction() {},
		decrementCounterLongAction() {},
		checkLongActionCallback: () => true,
		getEditorId: () => 1,
		asc_PasteData(format, elem, a, b, c, done) {
			pasted.push({ html: elem.innerHTML, doc: elem.ownerDocument.name, attached: elem.parentNode && elem.parentNode.ownerDocument.name });
			done();
		},
	});
	return { api, document, pasted };
}

test('PasteHtml parses the HTML in a sandboxed frame, not in the editor page', () => {
	const { api, document, pasted } = makeApi();
	let called = false;
	api._pluginMethod_PasteHtml('<b>hi</b>', () => { called = true; });

	assert.equal(called, true);
	assert.deepEqual(pasted, [{ html: '<b>hi</b>', doc: 'frame', attached: 'frame' }]);

	const frame = document.getElementById('pmpastehtmlframe');
	assert.ok(frame, 'the frame is added to the editor page');
	assert.equal(frame.getAttribute('sandbox'), 'allow-same-origin');
	assert.equal(document.getElementById('pmpastehtml'), null, 'nothing is parsed in the editor page');
	assert.equal(frame.contentWindow.document.getElementById('pmpastehtml'), null, 'the parsed element is removed after the paste');
});

test('PasteHtml reuses its frame', () => {
	const { api, document } = makeApi();
	api._pluginMethod_PasteHtml('<i>1</i>');
	const frame = document.getElementById('pmpastehtmlframe');
	api._pluginMethod_PasteHtml('<i>2</i>');
	assert.equal(document.body.children.filter((c) => c.id === 'pmpastehtmlframe').length, 1);
	assert.equal(document.getElementById('pmpastehtmlframe'), frame);
});
