// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();
	logicDocument.Api.sync_HighlightMailMergeFields = function () {};
	logicDocument.Api.sync_StartMailMerge = function () {};

	// Starts mail merge with rows and returns the list the document uses, field names first
	function load(rows)
	{
		const api = Object.create(Asc.asc_docs_api.prototype);
		api.WordControl = { m_oLogicDocument : logicDocument };
		api.asc_StartMailMergeByList(rows);
		return logicDocument.Get_MailMergeReceptionsList();
	}

	QUnit.module('asc_StartMailMergeByList');

	QUnit.test('the first row gives the field names, the rest the recipients', function (assert) {
		assert.deepEqual(load([['Name', 'City'], ['Anna', 'Oslo'], ['Bo', 'Rome']]),
			[['Name', 'City'], ['Anna', 'Oslo'], ['Bo', 'Rome']]);
		assert.deepEqual(load([['Name', 'City']]), [['Name', 'City']], 'no recipients');
		assert.deepEqual(load([['Name', '', 'Name'], ['Anna', 'x', 'y']]),
			[['Name', 'F2', 'Name1'], ['Anna', 'x', 'y']], 'an empty and a repeated name');
	});

	QUnit.test('a field name without text is named after its column', function (assert) {
		const row = ['Anna', 'a', 'b', 'c', 'Oslo'];
		[
			['undefined', ['Name', undefined, undefined, undefined, 'City']],
			['null', ['Name', null, null, null, 'City']],
			['left out', ['Name', , , , 'City']],
			['spaces', ['Name', ' ', '  ', '\t', 'City']],
		].forEach(function (names) {
			assert.deepEqual(load([names[1], row]), [['Name', 'F2', 'F3', 'F4', 'City'], row], names[0]);
		});
		assert.deepEqual(load([['Year', 2026, 2026], ['a', 'b', 'c']])[0].slice().sort(), ['2026', '20261', 'Year'], 'numbers');
	});

	QUnit.test('rows without a value are not recipients', function (assert) {
		const expected = [['Name', 'City'], ['Anna', 'Oslo'], ['Bo', 'Rome']];
		[
			['no cells', []],
			['empty cells', ['', '']],
			['spaces', ['  ', '\t']],
			['no values', [null, undefined]],
			['no row', null],
			['not a row', 'Anna'],
		].forEach(function (blank) {
			const row = blank[1];
			assert.deepEqual(load([row, ['Name', 'City'], row, ['Anna', 'Oslo'], row, row, ['Bo', 'Rome'], row]), expected, blank[0]);
		});
		assert.strictEqual(logicDocument.Get_MailMergeReceptionsCount(), 2);
	});

	QUnit.test('a row with one value is a recipient', function (assert) {
		assert.deepEqual(load([['Name', 'City'], ['', 'Oslo'], ['0', ''], ['Bo']]),
			[['Name', 'City'], ['', 'Oslo'], ['0', ''], ['Bo', '']]);
	});

	QUnit.test('values beyond the field names get a field of their own', function (assert) {
		assert.deepEqual(load([['Name', 'City'], ['Anna'], ['Bo', 'Rome', '2635']]),
			[['Name', 'City', 'F3'], ['Anna', '', ''], ['Bo', 'Rome', '2635']]);
		assert.deepEqual(load([['Name'], ['Anna', '', '', 'x'], ['Bo', '', 'y', '']]),
			[['Name', 'F3', 'F4'], ['Anna', '', 'x'], ['Bo', 'y', '']], 'columns without a value are left out');
		assert.deepEqual(load([['F2'], ['Anna', 'x']]),
			[['F2', 'F21'], ['Anna', 'x']], 'the name is in use');
	});

	QUnit.test('empty cells beyond the field names give no field', function (assert) {
		assert.deepEqual(load([['Name', 'City'], ['Anna', 'Oslo', '', ' ']]),
			[['Name', 'City'], ['Anna', 'Oslo']]);
	});

	QUnit.test('a list without values gives no fields and no recipients', function (assert) {
		[null, [], [[]], [['', ''], []]].forEach(function (rows) {
			assert.deepEqual(load(rows), [[]], JSON.stringify(rows));
		});
	});

	QUnit.module('asc_StartMailMerge');

	QUnit.test('a list the server refuses does not affect the next download', function (assert) {
		const api = Object.create(Asc.asc_docs_api.prototype);
		const events = [], loaded = [];
		api.sendEvent = function (name, id) { events.push([name, id]); };
		api.sync_StartAction = api.sync_EndAction = function () {};
		const saveWithParts = AscCommon.saveWithParts, loadFileContent = AscCommon.loadFileContent;
		AscCommon.saveWithParts = function () {};
		AscCommon.loadFileContent = function (url) { loaded.push(url); };
		const answer = function (status, data) {
			const additional = {c : 'save'};
			api._downloadAsUsingServer(null, {}, additional, {}, AscCommon.DownloadType.None);
			api.fCurCallback({type : 'save', status : status, data : data}, 200);
		};

		try {
			api.mailMergeFileData = {url : 'list.xlsx'};
			answer('ok', 'list.json');
			assert.deepEqual(loaded, ['list.json'], 'the converted list is fetched');

			api.mailMergeFileData = {url : 'broken.xlsx'};
			answer('err', '-80');
			assert.strictEqual(events.length, 1, 'the user gets an error');
			api.processSavedFile('letter.docx', AscCommon.DownloadType.None);
			assert.deepEqual(loaded, ['list.json'], 'the next file is not read as recipients');
		} finally {
			AscCommon.saveWithParts = saveWithParts;
			AscCommon.loadFileContent = loadFileContent;
		}
	});
});
