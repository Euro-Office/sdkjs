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
		api.errors = [];
		api.asc_StartMailMergeByList = function (list) { this.lists.push(list); };
		api.sendEvent = function (name, id) { if ('asc_onError' === name) this.errors.push(id); };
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
				check(api.lists, api.errors);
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

	['sep=;\r\n', '"sep=;"\r\n', 'sep=;\n'].forEach(function (line) {
		QUnit.test('leaves out the first line ' + JSON.stringify(line), function (assert) {
			const bytes = new TextEncoder().encode(line + 'Name;City\r\nAnna;Ishøj\r\n');
			run(assert, bytes, UTF8, Semicolon, function (lists) {
				assert.deepEqual(lists, [[['Name', 'City'], ['Anna', 'Ishøj']]]);
			});
		});
	});

	QUnit.test('splits with the delimiter from the text options, not the one in the sep= line', function (assert) {
		const bytes = new TextEncoder().encode('sep=;\nName,City\nAnna,Ishøj\n');
		run(assert, bytes, UTF8, Comma, function (lists) {
			assert.deepEqual(lists, [[['Name', 'City'], ['Anna', 'Ishøj']]]);
		});
	});

	QUnit.test('a header row alone starts mail merge without recipients', function (assert) {
		const bytes = new TextEncoder().encode('Name;City\r\n');
		run(assert, bytes, UTF8, Semicolon, function (lists, errors) {
			assert.deepEqual(lists, [[['Name', 'City']]]);
			assert.deepEqual(errors, []);
		});
	});

	QUnit.test('blank lines in the file are not recipients', function (assert) {
		const done = assert.async();
		const logicDocument = AscTest.CreateLogicDocument();
		logicDocument.Api.sync_HighlightMailMergeFields = function () {};
		logicDocument.Api.sync_StartMailMerge = function () {};
		const api = Object.create(Asc.asc_docs_api.prototype);
		api.WordControl = { m_oLogicDocument : logicDocument };
		api.asc_decodeBuffer = function (buffer, cp, callback) {
			Asc.asc_docs_api.prototype.asc_decodeBuffer.call(this, buffer, cp, function (text) {
				callback(text);
				assert.deepEqual(logicDocument.Get_MailMergeReceptionsList(),
					[['Name', 'City', 'F3'], ['Anna', 'Oslo', ''], ['Bo', 'Rome', 'x']]);
				done();
			});
		};
		const bytes = new TextEncoder().encode('\r\nName;City\r\n;\r\nAnna;Oslo\r\n\r\nBo;Rome;x\r\n;;\r\n');
		api.asc_StartMailMergeFromText(bytes, new Asc.asc_CTextOptions(UTF8, Semicolon));
	});

	const loadError = Asc.c_oAscError.ID.MailMergeLoadFile;
	[
		['an empty file', new Uint8Array(0)],
		['a file with only blank lines and delimiters', new TextEncoder().encode('\r\n\r\n;;\r\n  \r\n')],
		['a file with only a sep= line', new TextEncoder().encode('sep=;\r\n')],
		['a binary file', new Uint8Array([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52])],
		['a zip file such as xlsx', new Uint8Array([0x50, 0x4B, 0x03, 0x04, 0x14, 0x00, 0x06, 0x00, 0x08, 0x00, 0x00, 0x00, 0x21, 0x00])],
	].forEach(function (testCase) {
		QUnit.test(testCase[0] + ' reports a load error and keeps the recipients', function (assert) {
			run(assert, testCase[1], WINDOWS_1252, Semicolon, function (lists, errors) {
				assert.deepEqual(lists, []);
				assert.deepEqual(errors, [loadError]);
			});
		});
	});
});
