/*
 * SPDX-License-Identifier: AGPL-3.0-only
 * SPDX-FileCopyrightText: Euro-Office contributors
 */

$(function () {
	QUnit.module("Co-authoring changes size");

	QUnit.test("Changes saved in several batches are counted in full on the first batch", function (assert) {
		const coApi = new AscCommon.CDocsCoApi()._CoAuthoringApi;
		coApi._send = function () {};
		coApi.websocketMaxPayloadSize = 10;
		const changes = ["aaaaaa", "bbbbbb", "cccccc"];

		coApi.saveChanges(changes, null, -1);
		clearTimeout(coApi.saveCallbackErrorTimeOutId);
		assert.strictEqual(coApi.currentIndexEnd, 2, "first batch holds two changes");
		assert.strictEqual(coApi.get_serverChangesSize(), 18, "all changes counted after the first batch");

		coApi.saveChanges(changes, coApi.currentIndexEnd);
		clearTimeout(coApi.saveCallbackErrorTimeOutId);
		assert.strictEqual(coApi.get_serverChangesSize(), 18, "second batch is not counted again");
	});

	function save(changes, isResent) {
		const coApi = new AscCommon.CDocsCoApi()._CoAuthoringApi;
		const batches = [];
		coApi._send = function (data) { batches.push(data); };
		coApi.websocketMaxPayloadSize = 10;
		coApi.saveChanges(changes, null, -1);
		while (!batches[batches.length - 1]["endSaveChanges"]) {
			if (isResent) {
				clearTimeout(coApi.saveCallbackErrorTimeOutId);
				coApi._reSaveChanges(1);
			}
			coApi._onSavePartChanges({"changesIndex": batches.length, "syncChangesIndex": batches.length});
		}
		clearTimeout(coApi.saveCallbackErrorTimeOutId);
		return {coApi: coApi, batches: batches};
	}

	QUnit.test("Changes around the size limit are split and counted once", function (assert) {
		const cases = [
			{name: "just under the limit", sizes: [9], batches: [1]},
			{name: "at the limit", sizes: [10], batches: [1]},
			{name: "one change over the limit", sizes: [11], batches: [1]},
			{name: "a small change after the limit is reached", sizes: [10, 1], batches: [1, 1]},
			{name: "a small change just under the limit", sizes: [9, 1], batches: [2]},
			{name: "two changes that reach the limit together", sizes: [5, 5, 1], batches: [2, 1]},
			{name: "large change in the middle", sizes: [1, 50, 1], batches: [2, 1]},
			{name: "three batches", sizes: [10, 10, 10], batches: [1, 1, 1]}
		];
		cases.forEach(function (item) {
			const changes = item.sizes.map(function (size, index) { return String(index).repeat(size); });
			const total = item.sizes.reduce(function (sum, size) { return sum + size; }, 0);
			const result = save(changes);
			const sent = result.batches.map(function (batch) { return JSON.parse(batch["changes"]); });
			assert.deepEqual(sent.map(function (batch) { return batch.length; }), item.batches, item.name + ": batches");
			assert.deepEqual(sent.flat(), changes, item.name + ": every change is sent once, in order");
			assert.deepEqual(result.batches.map(function (batch) { return batch["startSaveChanges"]; }),
				item.batches.map(function (count, index) { return index === 0; }), item.name + ": only the first batch starts the save");
			assert.strictEqual(result.coApi.get_serverChangesSize(), total, item.name + ": size");
		});
	});

	QUnit.test("Changes that are sent again are not counted again", function (assert) {
		const result = save(["aaaaaaaaaa", "bbbbbbbbbb", "cccccccccc"], true);
		assert.strictEqual(result.batches.length, 5, "two of three batches are sent twice");
		assert.strictEqual(result.coApi.get_serverChangesSize(), 30);

		result.coApi.saveChanges(["dddd"], null, -1);
		clearTimeout(result.coApi.saveCallbackErrorTimeOutId);
		assert.strictEqual(result.coApi.get_serverChangesSize(), 34, "the next save is added");
	});
});
