/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Starts the form-script Workers from an opaque origin with no network.
 *
 * A Worker started by the editor page is same-origin with the document server
 * and inherits the editor's CSP, which only restricts scripts. A script that
 * escapes the controlled scope in the Worker could then still send field values
 * out through any network or storage API the Worker's denylist does not know
 * (WebSocketStream, import() of a JSON module, Storage Buckets, ...), and new
 * ones keep appearing.
 *
 * So the Workers are started inside a hidden iframe instead:
 *   - sandbox="allow-scripts" without allow-same-origin gives the frame, and
 *     every Worker it starts, an opaque origin: no cookies, storage, caches or
 *     origin private file system;
 *   - the frame's own CSP is default-src 'none', which the Blob Worker
 *     inherits on top of the editor's policy: no fetch, WebSocket, import(),
 *     beacon or any other request, whichever API makes it.
 *
 * The frame only relays: it starts one Worker per run from the worker source
 * the host sends once, forwards the run input and the first reply over a
 * MessagePort, and terminates the Worker. createWorker() returns a Worker-like
 * proxy, so FormScriptRunner (formScriptHost.js) is unchanged.
 *
 * The frame's inline script needs 'unsafe-inline', which the editor pages'
 * script-src allows.
 */
(function (root, factory) {
	if (typeof module === 'object' && module.exports) module.exports = factory();
	else { root.AscPDF = root.AscPDF || {}; root.AscPDF.FormScriptSandboxFrame = factory(); }
}(typeof self !== 'undefined' ? self : this, function () {
	'use strict';

	var FRAME_CSP = "default-src 'none'; script-src 'unsafe-inline' 'unsafe-eval' blob:; worker-src blob:";

	// Runs inside the frame; serialized into its srcdoc, so it must not
	// reference anything outside itself.
	function frameMain() {
		'use strict';
		var port = null;
		var url = null;
		var workers = Object.create(null);

		window.addEventListener('message', function onInit(e) {
			// only the editor that created this frame may set it up, once
			var m = e.data || {};
			if (port || e.source !== window.parent || m.type !== 'init' || typeof m.source !== 'string' || !e.ports || !e.ports[0])
				return;
			window.removeEventListener('message', onInit);
			url = URL.createObjectURL(new Blob([m.source], { type: 'application/javascript' }));
			port = e.ports[0];
			port.onmessage = onRequest;
			port.postMessage({ type: 'ready' });
		});

		function send(key, type, data) {
			port.postMessage({ key: key, type: type, data: data });
		}
		function stop(key) {
			var w = workers[key];
			if (!w)
				return;
			delete workers[key];
			w.terminate();
		}
		function onRequest(e) {
			var m = e.data || {};
			var key = m.key;
			if (m.type === 'terminate') {
				stop(key);
				return;
			}
			if (m.type !== 'run' || workers[key])
				return;
			var w;
			try {
				w = new Worker(url);
			}
			catch (err) {
				send(key, 'error', String(err && err.message || err));
				return;
			}
			workers[key] = w;
			// one reply per run: forward the first and stop the Worker
			w.onmessage = function (ev) {
				if (!workers[key])
					return;
				send(key, 'message', ev.data);
				stop(key);
			};
			w.onerror = function (ev) {
				if (ev && ev.preventDefault)
					ev.preventDefault();
				if (!workers[key])
					return;
				send(key, 'error', String(ev && ev.message));
				stop(key);
			};
			w.postMessage(m.data);
		}
	}

	function frameDocument() {
		return '<!DOCTYPE html><html><head>' +
			'<meta http-equiv="Content-Security-Policy" content="' + FRAME_CSP + '">' +
			'</head><body><script>(' + frameMain.toString() + ')();</script></body></html>';
	}

	// oDocument: the editor document the frame is attached to.
	// sWorkerSource: the Worker script (AscPDF.__formSandboxWorkerSource).
	// Returns createWorker(), for FormScriptRunner.
	function createFrameWorkerFactory(oDocument, sWorkerSource) {
		var oFrame = null;
		var oPort = null;
		var bReady = false;
		var aPending = [];
		var oProxies = Object.create(null);
		var nSeq = 0;

		function dispatch(e) {
			var m = e.data || {};
			if (m.type === 'ready') {
				bReady = true;
				var aQueue = aPending;
				aPending = [];
				aQueue.forEach(send);
				return;
			}
			var oProxy = oProxies[m.key];
			if (!oProxy)
				return;
			if (m.type === 'message' && oProxy.onmessage)
				oProxy.onmessage({ data: m.data });
			else if (m.type === 'error' && oProxy.onerror)
				oProxy.onerror({ message: m.data });
		}

		function send(oMsg) {
			// a run whose proxy was terminated before the frame was ready is dropped
			if (oMsg.type === 'run' && !oProxies[oMsg.key])
				return;
			if (bReady)
				oPort.postMessage(oMsg);
			else
				aPending.push(oMsg);
		}

		// Set up the frame on every load: the first load event can belong to the
		// initial about:blank document in some browsers. The frame answers
		// 'ready' only once its script has taken the port, and requests wait for
		// that answer.
		function onFrameLoad() {
			if (bReady || !oFrame.contentWindow)
				return;
			var oChannel = new MessageChannel();
			if (oPort)
				oPort.close();
			oPort = oChannel.port1;
			oPort.onmessage = dispatch;
			// The frame's origin is opaque, so '*' is the only target origin that
			// reaches it; only the worker source is sent this way, the run data
			// goes over the port.
			oFrame.contentWindow.postMessage({ type: 'init', source: sWorkerSource }, '*', [oChannel.port2]);
		}

		function ensureFrame() {
			if (oFrame && oFrame.isConnected !== false)
				return;
			// a frame that was removed from the page took its Workers with it;
			// start over with a new one
			Object.keys(oProxies).forEach(function (sKey) {
				var oProxy = oProxies[sKey];
				delete oProxies[sKey];
				if (oFrame && oProxy.onerror)
					oProxy.onerror({ message: 'form-sandbox frame removed' });
			});
			bReady = false;
			aPending = [];
			if (oPort)
				oPort.close();
			oPort = null;

			oFrame = oDocument.createElement('iframe');
			oFrame.setAttribute('sandbox', 'allow-scripts');
			oFrame.setAttribute('aria-hidden', 'true');
			oFrame.setAttribute('tabindex', '-1');
			oFrame.setAttribute('title', 'form-script sandbox');
			oFrame.style.display = 'none';
			oFrame.addEventListener('load', onFrameLoad);
			oFrame.srcdoc = frameDocument();
			(oDocument.body || oDocument.documentElement).appendChild(oFrame);
		}

		return function createWorker() {
			ensureFrame();
			var key = ++nSeq;
			var oProxy = {
				onmessage: null,
				onerror: null,
				postMessage: function (data) {
					send({ type: 'run', key: key, data: data });
				},
				terminate: function () {
					if (!oProxies[key])
						return;
					delete oProxies[key];
					send({ type: 'terminate', key: key });
				}
			};
			oProxies[key] = oProxy;
			return oProxy;
		};
	}

	return {
		createFrameWorkerFactory: createFrameWorkerFactory,
		FRAME_CSP: FRAME_CSP,
		// tests only
		_frameDocument: frameDocument
	};
}));
