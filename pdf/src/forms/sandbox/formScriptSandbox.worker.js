/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Web Worker entry for the PDF form-script sandbox.
 *
 * Not loaded on its own: build/scripts/gen-form-sandbox-worker.cjs concatenates
 * formScriptSandbox.js and this file into formScriptSandboxWorkerBlob.js, and
 * formScriptSandboxFrame.js starts the Worker from that source as a Blob URL,
 * inside its opaque-origin frame. So self.AscPDFFormSandbox is already defined
 * when this runs.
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

	// Defense in depth. The boundary that keeps field values in is where the
	// Worker is started (formScriptSandboxFrame.js): an opaque-origin frame
	// whose own CSP is default-src 'none', which the Worker inherits, so it has
	// no network and no storage whatever API a script finds. This list removes
	// the known capabilities on top, in case a host starts the Worker without
	// that frame or a browser does not apply the frame's policy to it.
	//
	// A denylist cannot be complete: dynamic import() is syntax and cannot be
	// deleted, and new platform APIs appear over time. Do not rely on it alone.
	//
	// Remove each capability on whichever object in the prototype chain actually
	// owns it, not only on `self` or `navigator`: most of these are inherited
	// getters (caches, indexedDB, WorkerNavigator.prototype.storage, ...), and
	// shadowing the instance alone leaves the getter one `delete` away. The
	// owning property becomes a non-writable, non-configurable `undefined`, so
	// neither the bareword, a prototype walk nor a delete gets it back. Each step
	// is wrapped: an absent or already non-configurable entry is skipped.
	(function hardenRealm() {
		var caps = [
			'XMLHttpRequest', 'fetch', 'WebSocket', 'WebSocketStream', 'EventSource',
			'importScripts', 'Worker', 'SharedWorker',
			'caches', 'indexedDB', 'FontFace', 'fonts', 'BroadcastChannel',
			'WebTransport', 'RTCPeerConnection', 'webkitRTCPeerConnection',
			'webkitRequestFileSystem', 'webkitRequestFileSystemSync',
			'webkitResolveLocalFileSystemURL', 'webkitResolveLocalFileSystemSyncURL'
		];
		// sendBeacon can POST to any URL; storage reaches the origin private file
		// system; storageBuckets opens buckets with their own caches (and so
		// caches.add(url)); serviceWorker registers scripts.
		var navCaps = ['sendBeacon', 'storage', 'storageBuckets', 'serviceWorker'];
		function neutralize(obj, k) {
			try { Object.defineProperty(obj, k, { value: undefined, writable: false, configurable: false }); }
			catch (e) {}
		}
		function neutralizeChain(start, list) {
			for (var i = 0; i < list.length; i++) {
				for (var o = start; o; o = Object.getPrototypeOf(o)) {
					if (Object.getOwnPropertyDescriptor(o, list[i]))
						neutralize(o, list[i]);
				}
			}
		}
		neutralizeChain(self, caps);
		try {
			if (self.navigator)
				neutralizeChain(self.navigator, navCaps);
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
