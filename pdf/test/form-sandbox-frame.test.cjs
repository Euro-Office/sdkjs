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

// --- the real frame script -------------------------------------------------
// The tests above emulate the frame. These run frameMain itself, taken out of
// the srcdoc the factory builds, in a separate vm context that stands in for
// the frame's window, and start "Workers" in further vm contexts from the
// Blob the frame builds, i.e. from the real generated Worker source. What
// they cannot show is that a browser applies the sandbox and the CSP to the
// frame and its Workers; that was probed in Chromium, Firefox and WebKit.
const vm = require('node:vm');
const path = require('node:path');
const fs = require('node:fs');

function loadWorkerSource() {
	const ctx = vm.createContext({});
	ctx.self = ctx;
	vm.runInContext(fs.readFileSync(path.resolve(__dirname, '../src/forms/sandbox/formScriptSandboxWorkerBlob.js'), 'utf8'), ctx);
	return ctx.AscPDF.__formSandboxWorkerSource;
}

// A browser-like frame: a vm context running the srcdoc's script. The
// returned log records the Workers the frame starts and terminates.
function makeRealFrameDocument() {
	const log = { blobs: [], workers: [], terminated: 0, frames: [] };
	const doc = { body: null };
	doc.body = {
		appendChild(oFrame) {
			oFrame.isConnected = true;
			log.frames.push(oFrame);
			const listeners = [];
			const parentWindow = {};
			const blobs = Object.create(null);
			let nBlob = 0;
			class FrameWorker {
				constructor(url) {
					const sSource = blobs[url];
					assert.strictEqual(typeof sSource, 'string', 'Worker started from an unknown URL');
					const wctx = vm.createContext({ console });
					wctx.self = wctx;
					wctx.postMessage = (data) => setImmediate(() => this.onmessage && this.onmessage({ data }));
					vm.runInContext(sSource, wctx);
					this._ctx = wctx;
					this._terminated = false;
					log.workers.push(this);
				}
				postMessage(data) {
					const clone = structuredClone(data);
					setImmediate(() => { if (!this._terminated) this._ctx.onmessage({ data: clone }); });
				}
				terminate() {
					this._terminated = true;
					log.terminated++;
				}
			}
			const frameWindow = {
				parent: parentWindow,
				addEventListener: (t, fn) => { if (t === 'message') listeners.push(fn); },
				removeEventListener: (t, fn) => { const i = listeners.indexOf(fn); if (i !== -1) listeners.splice(i, 1); },
			};
			const fctx = vm.createContext({
				window: frameWindow,
				Blob: class { constructor(parts, opts) { this.text = parts.join(''); this.type = opts && opts.type; } },
				URL: { createObjectURL: (b) => { const u = 'blob:frame/' + (++nBlob); blobs[u] = b.text; log.blobs.push(b); return u; } },
				Worker: FrameWorker,
			});
			const sScript = /<script>([\s\S]*)<\/script>/.exec(oFrame.srcdoc)[1];
			vm.runInContext(sScript, fctx);
			oFrame.contentWindow = {
				postMessage(msg, target, ports) {
					const ev = { data: msg, source: oFrame._fakeSource || parentWindow, ports: ports || [] };
					(ports || []).forEach((p) => allPorts.push(p));
					setImmediate(() => listeners.slice().forEach((fn) => fn(ev)));
				},
			};
			setImmediate(() => oFrame.fire('load'));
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
	return { doc, log };
}

test('the srcdoc carries FRAME_CSP, which allows no network or same-origin access', () => {
	const doc = makeDocument();
	Frame.createFrameWorkerFactory(doc, 'SRC')();
	const sSrcdoc = doc.frames[0].srcdoc;
	assert.ok(sSrcdoc.includes('<meta http-equiv="Content-Security-Policy" content="' + Frame.FRAME_CSP + '">'));
	const oDirectives = Object.create(null);
	Frame.FRAME_CSP.split(';').map((d) => d.trim().split(/\s+/)).forEach((a) => { oDirectives[a[0]] = a.slice(1); });
	assert.deepStrictEqual(oDirectives['default-src'], ["'none'"]);
	// nothing that fetches falls back to anything but 'none'
	for (const sDirective of ['connect-src', 'img-src', 'font-src', 'media-src', 'object-src', 'frame-src', 'child-src', 'style-src', 'form-action'])
		assert.ok(!(sDirective in oDirectives), sDirective + ' is set');
	// scripts only inline (the frame script) and from blob: (the Worker)
	for (const sDirective of ['script-src', 'worker-src']) {
		for (const sSource of oDirectives[sDirective])
			assert.ok(["'unsafe-inline'", "'unsafe-eval'", 'blob:'].includes(sSource), sDirective + ' allows ' + sSource);
	}
});

test('the real frame script runs scripts in Workers built from the source it was sent', async () => {
	const { doc, log } = makeRealFrameDocument();
	const sSource = loadWorkerSource();
	const runner = new FormScriptRunner({ createWorker: Frame.createFrameWorkerFactory(doc, sSource), timeoutMs: 2000 });
	const fields = { a: { value: '2', type: 'text' } };
	const plans = await Promise.all([
		runner.evaluate(fields, 'event.value = this.getField("a").value + "!";', { name: 'Calculate', value: '', target: { name: 'a' } }),
		runner.evaluate(fields, 'this.getField("a").value = 7;', { name: 'MouseUp', value: '', target: { name: 'a' } }),
	]);
	assert.strictEqual(plans[0].event.value, '2!');
	assert.deepStrictEqual(plans[1].writes, [{ name: 'a', value: '7' }]);
	// the frame built one Blob from the source and started a Worker per run
	assert.strictEqual(log.blobs.length, 1);
	assert.strictEqual(log.blobs[0].text, sSource);
	assert.strictEqual(log.blobs[0].type, 'application/javascript');
	assert.strictEqual(log.workers.length, 2);
	// and terminated each after its reply
	await new Promise((r) => setTimeout(r, 10));
	assert.strictEqual(log.terminated, 2);
});

test('the real frame script ignores an init that does not come from the editor', async () => {
	const { doc, log } = makeRealFrameDocument();
	const createWorker = Frame.createFrameWorkerFactory(doc, loadWorkerSource());
	const w = createWorker();
	// the first load's init seems to come from some other window
	log.frames[0]._fakeSource = {};
	let reply = null;
	w.onmessage = (e) => { reply = e.data; };
	w.postMessage({ id: 1, input: { script: 'event.value = "x";', event: { name: 'x' }, fields: {} } });
	await new Promise((r) => setTimeout(r, 20));
	assert.strictEqual(log.blobs.length, 0);
	assert.strictEqual(reply, null);

	// a later load from the editor sets it up, and the queued run goes through
	delete log.frames[0]._fakeSource;
	log.frames[0].fire('load');
	await new Promise((r) => setTimeout(r, 20));
	assert.strictEqual(log.blobs.length, 1);
	assert.strictEqual(reply && reply.result.event.value, 'x');
});
