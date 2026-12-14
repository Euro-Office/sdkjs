// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const UTF8 = 46, WINDOWS_1252 = 44;
	const Comma = AscCommon.c_oAscCsvDelimiter.Comma, Semicolon = AscCommon.c_oAscCsvDelimiter.Semicolon;

	// An api object whose asc_StartMailMergeByList only records the list it gets
	function recordingApi()
	{
		const api = Object.create(Asc.asc_docs_api.prototype);
		api.lists = [];
		api.asc_StartMailMergeByList = function (list) { this.lists.push(list); };
		return api;
	}

	function run(assert, bytes, codePage, delimiter, check)
	{
		const done = assert.async();
		const api = recordingApi();
		const options = new Asc.asc_CTextOptions(codePage, delimiter);
		api.asc_decodeBuffer = function (buffer, cp, callback) {
			Asc.asc_docs_api.prototype.asc_decodeBuffer.call(this, buffer, cp, function (text) {
				callback(text);
				check(api.lists);
				done();
			});
		};
		api.asc_StartMailMergeFromText(bytes, options);
	}

	QUnit.module('Mail merge from CSV');

	QUnit.test('the first row gives the field names, the rest the recipients', function (assert) {
		const bytes = new TextEncoder().encode('Name,City\r\nAnna,Ishøj\r\nBo,Herlev\r\n');
		run(assert, bytes, UTF8, Comma, function (lists) {
			assert.deepEqual(lists, [[['Name', 'City'], ['Anna', 'Ishøj'], ['Bo', 'Herlev']]]);
		});
	});

	QUnit.test('uses the delimiter from the text options', function (assert) {
		const bytes = new TextEncoder().encode('Name;Amount\nAnna;1,50\n');
		run(assert, bytes, UTF8, Semicolon, function (lists) {
			assert.deepEqual(lists, [[['Name', 'Amount'], ['Anna', '1,50']]]);
		});
	});

	QUnit.test('keeps delimiters inside quoted fields', function (assert) {
		const bytes = new TextEncoder().encode('Name,Address\n"Hansen, Anna","Vejen 1, 2635 Ishøj"\n');
		run(assert, bytes, UTF8, Comma, function (lists) {
			assert.deepEqual(lists, [[['Name', 'Address'], ['Hansen, Anna', 'Vejen 1, 2635 Ishøj']]]);
		});
	});

	QUnit.test('decodes with the code page from the text options', function (assert) {
		// "Navn\nSøren\n" in Windows-1252
		const bytes = new Uint8Array([0x4E, 0x61, 0x76, 0x6E, 0x0A, 0x53, 0xF8, 0x72, 0x65, 0x6E, 0x0A]);
		run(assert, bytes, WINDOWS_1252, Comma, function (lists) {
			assert.deepEqual(lists, [[['Navn'], ['Søren']]]);
		});
	});
});
