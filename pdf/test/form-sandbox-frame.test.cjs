/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Tests for the host side of pdf/src/forms/sandbox/formScriptSandboxFrame.js:
// the frame it creates and the Worker-like proxies that relay through it.
// The frame itself is emulated (no browser here): on load it takes the port
// from the init message and answers like frameMain does. That the frame's
// policy really applies to its Workers was checked in Chromium, Firefox and
// WebKit; see the PR for the probe results.
const { test, after } = require('node:test');
const assert = require('node:assert');
const Frame = require('../src/forms/sandbox/formScriptSandboxFrame.js');
const { FormScriptRunner } = require('../src/forms/sandbox/formScriptHost.js');

// Node MessagePorts keep the process alive until closed; closing the frame's
// end closes the pair.
const allPorts = [];
after(async () => {
	// let frames created by the last test finish loading first
	await new Promise((r) => setTimeout(r, 20));
	allPorts.forEach((p) => p.close());
});

// A fake document whose iframes behave like the real frame: one Worker per
// 'run' that echoes back, 'terminate' stops it.
function makeDocument(opts) {
	opts = opts || {};
	const doc = { frames: [], started: [], terminated: [], body: null };
	doc.body = {
		appendChild(oFrame) {
			oFrame.isConnected = true;
			doc.frames.push(oFrame);
			const contentWindow = {
				postMessage(msg, target, ports) {
					if (msg.type !== 'init' || !ports || !ports[0])
						return;
					doc.initSource = msg.source;
					doc.initTarget = target;
					const port = ports[0];
					allPorts.push(port);
					port.onmessage = (e) => {
						const m = e.data;
						if (m.type === 'run') {
							doc.started.push(m.key);
							if (opts.hang)
								return;
							port.postMessage({ key: m.key, type: 'message', data: { id: m.data.id, result: { event: { value: 'echo:' + m.data.input.script } } } });
						}
						else if (m.type === 'terminate') {
							doc.terminated.push(m.key);
						}
					};
					port.postMessage({ type: 'ready' });
				},
			};
			oFrame.contentWindow = contentWindow;
			// an initial about:blank load that ignores messages comes first in
			// some browsers; the factory must set up again on the real load
			setTimeout(() => {
				const real = contentWindow.postMessage;
				contentWindow.postMessage = () => {};
				oFrame.fire('load');
				contentWindow.postMessage = real;
				setTimeout(() => oFrame.fire('load'), 0);
			}, 0);
		},
	};
	doc.createElement = (tag) => {
		assert.strictEqual(tag, 'iframe');
		const listeners = {};
		const attrs = {};
		return {
			style: {},
			setAttribute(k, v) { attrs[k] = v; },
			getAttribute(k) { return attrs[k]; },
			addEventListener(t, fn) { (listeners[t] = listeners[t] || []).push(fn); },
			fire(t) { (listeners[t] || []).forEach((fn) => fn()); },
		};
	};
	return doc;
}

test('the frame is an opaque-origin sandbox with a no-network policy', () => {
	const doc = makeDocument();
	Frame.createFrameWorkerFactory(doc, 'worker source')();
	const oFrame = doc.frames[0];
	assert.strictEqual(oFrame.getAttribute('sandbox'), 'allow-scripts');
	assert.strictEqual(oFrame.style.display, 'none');
	assert.match(oFrame.srcdoc, /<meta http-equiv="Content-Security-Policy" content="default-src 'none'; /);
	assert.ok(!/allow-same-origin/.test(oFrame.getAttribute('sandbox')));
	// the frame script is self-contained and valid JS
	const sScript = /<script>([\s\S]*)<\/script>/.exec(oFrame.srcdoc)[1];
	assert.doesNotThrow(() => new Function(sScript));
});

test('runs relay through the frame once it is ready, and the source is sent once', async () => {
	const doc = makeDocument();
	const runner = new FormScriptRunner({ createWorker: Frame.createFrameWorkerFactory(doc, 'SRC'), timeoutMs: 1000 });
	const plans = await Promise.all([
		runner.evaluate({}, 'one', { name: 'x' }),
		runner.evaluate({}, 'two', { name: 'x' }),
	]);
	assert.deepStrictEqual(plans.map((p) => p.event.value), ['echo:one', 'echo:two']);
	assert.strictEqual(doc.frames.length, 1);
	assert.strictEqual(doc.initSource, 'SRC');
	assert.strictEqual(doc.initTarget, '*');
	// each run's Worker is terminated after its reply (the terminate message
	// reaches the frame one port tick later)
	await new Promise((r) => setTimeout(r, 10));
	assert.deepStrictEqual(doc.terminated.sort(), doc.started.sort());
});

test('a timed-out run terminates its Worker in the frame and fails closed', async () => {
	const doc = makeDocument({ hang: true });
	const runner = new FormScriptRunner({ createWorker: Frame.createFrameWorkerFactory(doc, 'SRC'), timeoutMs: 50 });
	await assert.rejects(runner.evaluate({}, 'while (true) {}', { name: 'x' }), /form-sandbox timeout/);
	await new Promise((r) => setTimeout(r, 10));
	assert.deepStrictEqual(doc.terminated, doc.started);
	assert.strictEqual(doc.started.length, 1);
});

test('a run terminated before the frame is ready is never started', async () => {
	const doc = makeDocument();
	const createWorker = Frame.createFrameWorkerFactory(doc, 'SRC');
	const w = createWorker();
	w.postMessage({ id: 1, input: { script: 'x' } });
	w.terminate();
	const w2 = createWorker();
	const reply = new Promise((resolve) => { w2.onmessage = (e) => resolve(e.data); });
	w2.postMessage({ id: 2, input: { script: 'y' } });
	assert.strictEqual((await reply).result.event.value, 'echo:y');
	assert.strictEqual(doc.started.length, 1);
});

test('a frame removed from the page is replaced, and its pending runs fail', async () => {
	const doc = makeDocument({ hang: true });
	const createWorker = Frame.createFrameWorkerFactory(doc, 'SRC');
	const w = createWorker();
	const failed = new Promise((resolve) => { w.onerror = (e) => resolve(e.message); });
	w.postMessage({ id: 1, input: { script: 'x' } });
	await new Promise((r) => setTimeout(r, 10));
	doc.frames[0].isConnected = false;
	createWorker();
	assert.strictEqual(await failed, 'form-sandbox frame removed');
	assert.strictEqual(doc.frames.length, 2);
});
