/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Web Worker entry for the PDF form-script sandbox.
 *
 * Not loaded on its own: build/scripts/gen-form-sandbox-worker.cjs concatenates
 * formScriptSandbox.js and this file into formScriptSandboxWorkerBlob.js, and
 * the bridge starts the Worker from that source as a Blob URL. So
 * self.AscPDFFormSandbox is already defined when this runs.
 *
 * The host starts a fresh Worker for every script and terminates it after the
 * reply, so nothing a script does to this realm outlives that script.
 *
 * Protocol:
 *   host -> worker : { id, input: { script, event, fields, color } }
 *   worker -> host : { id, result: { event, writes, apiCalls, error } }
 */
/* eslint-env worker */
(function () {
	'use strict';
	var sandbox = self.AscPDFFormSandbox;

	// Defense in depth: the Worker is same-origin with the document server, so a
	// script that escapes the controlled argument scope would otherwise keep this
	// realm's network and storage reach. Take it away here.
	//
	// This runs inside the realm, so it needs no cooperation from the page that
	// started the Worker and holds even when that page sets no policy of its own.
	// Two things it cannot cover, both handled elsewhere: dynamic import() is
	// syntax and cannot be deleted, and new platform APIs appear over time. A
	// Blob Worker inherits the starting document's script-src, so an editor page
	// that pins script-src to 'self' blob: already stops cross-origin import()
	// from here; that is the editor's own CSP and is independent of this list.
	//
	// Remove each capability on whichever object in the realm's prototype chain
	// actually owns it, not only on `self`: many of these (caches, indexedDB,
	// fonts, ...) are inherited getters, and shadowing `self` alone leaves the
	// getter reachable by walking the prototype. Redefining the owning property
	// as a non-writable `undefined` closes both the bareword and the prototype
	// walk. Each step is wrapped: a non-configurable or absent entry is skipped.
	(function hardenRealm() {
		var caps = [
			'XMLHttpRequest', 'fetch', 'WebSocket', 'EventSource',
			'importScripts', 'Worker', 'SharedWorker',
			'caches', 'indexedDB', 'FontFace', 'fonts', 'BroadcastChannel',
			'WebTransport', 'RTCPeerConnection', 'webkitRTCPeerConnection'
		];
		function neutralize(obj, k) {
			try { Object.defineProperty(obj, k, { value: undefined, writable: false, configurable: true }); }
			catch (e) {}
		}
		for (var i = 0; i < caps.length; i++) {
			var k = caps[i];
			for (var o = self; o; o = Object.getPrototypeOf(o)) {
				if (Object.getOwnPropertyDescriptor(o, k))
					neutralize(o, k);
			}
			try { delete self[k]; } catch (e) {}
		}
		// navigator.sendBeacon can POST to any URL; navigator.storage reaches the
		// origin private file system (getDirectory) from a dedicated Worker.
		// navigator itself is not removable, so neutralize these on the instance
		// (shadows the proto).
		try {
			if (self.navigator) {
				if (self.navigator.sendBeacon)
					neutralize(self.navigator, 'sendBeacon');
				if (self.navigator.storage)
					neutralize(self.navigator, 'storage');
			}
		} catch (e) {}
	})();

	self.onmessage = function (e) {
		var msg = e.data || {};
		var reply = { id: msg.id };
		try {
			reply.result = sandbox.runFormScript(msg.input || {});
		} catch (err) {
			// Script errors are caught inside runFormScript; a throw here is a
			// sandbox bug. Report it instead of letting the host time out.
			reply.result = { event: null, writes: {}, apiCalls: [], error: { kind: 'infra', message: String(err && err.message || err) } };
		}
		self.postMessage(reply);
	};
})();
