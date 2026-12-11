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
});
