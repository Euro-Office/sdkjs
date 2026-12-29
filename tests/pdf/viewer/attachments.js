/*
 * SPDX-License-Identifier: AGPL-3.0-only
 * SPDX-FileCopyrightText: Euro-Office contributors
 */

"use strict";

$(function ()
{
	const api = Asc.PDFEditorApi.prototype;
	const PDF = "%PDF-1.7\n";

	function toBytes(text)
	{
		return new Uint8Array(Array.from(text, function (char) {return char.charCodeAt(0);}));
	}
	// files: [{name, size, data}], data is null if the engine cannot read the file
	function createApi(files)
	{
		let editor = Object.create(api);
		let file   = AscViewer.createEmptyFile();
		file.isValid        = function () {return true;};
		file.getAttachments = function ()
		{
			return files.map(function (item, index) {return {"index" : index, "size" : item.size, "name" : item.name};});
		};
		file.getAttachment = function (index) {return files[index].data;};
		editor.DocumentRenderer = {file : file};
		return editor;
	}
	function getName(name)
	{
		return createApi([{name : name, size : 1, data : null}]).asc_getAttachments()[0]["name"];
	}

	QUnit.module("PDF attachments");

	QUnit.test("List the embedded files", function (assert)
	{
		let editor = createApi([
			{name : "Urkunde.PDF", size : 2048, data : toBytes(PDF)},
			{name : "data.xml", size : -1, data : toBytes("<a/>")}
		]);
		assert.deepEqual(editor.asc_getAttachments(), [
			{"index" : 0, "size" : 2048, "name" : "Urkunde.PDF", "isPdf" : true},
			{"index" : 1, "size" : -1, "name" : "data.xml", "isPdf" : false}
		], "name, size and type of each file");

		assert.deepEqual(createApi([]).asc_getAttachments(), [], "no embedded files");
		assert.deepEqual(Object.create(api).asc_getAttachments(), [], "no document");
	});

	QUnit.test("Names from the document are made safe", function (assert)
	{
		assert.strictEqual(getName("Übersetzung ß 2.pdf"), "Übersetzung ß 2.pdf", "letters and spaces stay");
		assert.strictEqual(getName("..\\..\\Startup\\run.bat"), "run.bat", "no Windows folders");
		assert.strictEqual(getName("../../etc/file.txt"), "file.txt", "no Unix folders");
		assert.strictEqual(getName("invoice\u202Efdp.exe"), "invoicefdp.exe", "no character that turns the text round");
		assert.strictEqual(getName("a\u0000b\n.pdf"), "ab.pdf", "no control characters");
		assert.strictEqual(getName(""), "attachment", "a file without a name");
		assert.strictEqual(getName("folder/"), "attachment", "a folder without a name");
	});

	QUnit.test("Save a file", function (assert)
	{
		let data   = toBytes("<a/>");
		let editor = createApi([{name : "dir/data.xml", size : 4, data : data}, {name : "broken.pdf", size : 4, data : null}]);

		let saved = [];
		let download = AscCommon.DownloadFileFromBytes;
		AscCommon.DownloadFileFromBytes = function (bytes, name, mime) {saved.push([bytes, name, mime]);};
		try
		{
			assert.strictEqual(editor.asc_saveAttachment(0), true, "the file is saved");
			assert.deepEqual(saved, [[data, "data.xml", "application/octet-stream"]], "with its content and safe name");
			assert.strictEqual(editor.asc_saveAttachment(1), false, "an unreadable file is reported");
			assert.strictEqual(editor.asc_saveAttachment(7), false, "an unknown file is reported");
			assert.strictEqual(saved.length, 1, "nothing else is saved");
		}
		finally
		{
			AscCommon.DownloadFileFromBytes = download;
		}
	});

	QUnit.test("Open only real PDF files", function (assert)
	{
		let editor = createApi([
			{name : "a.pdf", size : 9, data : toBytes(PDF)},
			{name : "b.pdf", size : 9, data : toBytes("\r\n" + PDF)},
			{name : "c.pdf", size : 9, data : toBytes("<html><script>1</script></html>")},
			{name : "d.pdf", size : 9, data : null}
		]);

		let opened = [], types = [];
		let open = window.open, createUrl = window.URL.createObjectURL, timer = window.setTimeout;
		window.open = function (url, target, features) {opened.push([url, target, features]);};
		window.URL.createObjectURL = function (blob) {types.push(blob.type); return "blob:" + types.length;};
		window.setTimeout = function () {return 0;};
		let results;
		try
		{
			results = [0, 1, 2, 3].map(function (index) {return editor.asc_openAttachment(index);});
		}
		finally
		{
			window.open = open;
			window.URL.createObjectURL = createUrl;
			window.setTimeout = timer;
		}

		assert.deepEqual(results, [true, true, false, false], "a web page named .pdf and an unreadable file are not opened");
		assert.deepEqual(opened, [["blob:1", "_blank", "noopener"], ["blob:2", "_blank", "noopener"]], "in a new tab without access to the editor");
		assert.deepEqual(types, ["application/pdf", "application/pdf"], "as PDF");
	});

	QUnit.test("An engine without attachments", function (assert)
	{
		let file = AscViewer.createEmptyFile();
		file.nativeFile = {};
		assert.deepEqual(file.getAttachments(), [], "no list");
		assert.strictEqual(file.getAttachment(0), null, "no content");

		file.nativeFile = {
			"getAttachments" : function () {return [{"index" : 0, "size" : 1, "name" : "a"}];},
			"getAttachment"  : function (index) {return "file " + index;}
		};
		assert.strictEqual(file.getAttachments().length, 1, "the list of the engine");
		assert.strictEqual(file.getAttachment(3), "file 3", "the content from the engine");
	});
});
