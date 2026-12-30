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
	// files: [{name, size, data, desc, editable}], data is null if the engine cannot read the file
	function createApi(files, isOldEngine)
	{
		let editor = Object.create(api);
		let file   = AscViewer.createEmptyFile();
		file.isValid        = function () {return true;};
		file.getAttachments = function ()
		{
			return files.map(function (item, index) {return {"index" : index, "size" : item.size, "name" : item.name, "desc" : item.desc, "editable" : item.editable};});
		};
		file.nativeFile = isOldEngine ? {} : {"canEditAttachments" : function () {return true;}};
		file.getAttachment = function (index) {return files[index].data;};
		let doc = {
			Viewer           : {file : file},
			IsLocked         : false,
			DoAction         : function (action) {this.IsLocked || action.call(editor);},
			Id               : "doc"
		};
		doc.Get_Id = doc.GetId = function () {return doc.Id;};
		doc.attachments = new AscPDF.CPdfAttachments(doc);
		editor.DocumentRenderer  = {file : file, getPDFDoc : function () {return doc;}};
		editor.isRestrictionView = function () {return !!editor.isView;};
		editor.events    = [];
		editor.sendEvent = function () {editor.events.push(Array.from(arguments));};
		return editor;
	}
	// Runs the action with a history that keeps the changes
	function record(action)
	{
		let changes = [], history = AscCommon.History, id = 0, newId = AscCommon.g_oIdCounter.Get_NewId;
		AscCommon.History = {Add : function (change) {changes.push(change);}};
		AscCommon.g_oIdCounter.Get_NewId = function () {return "id" + (++id);};
		try
		{
			action();
		}
		finally
		{
			AscCommon.History = history;
			AscCommon.g_oIdCounter.Get_NewId = newId;
		}
		return changes;
	}
	// The change as a co-author or the server gets it
	function send(change, doc)
	{
		let writer = new AscCommon.CMemory();
		change.WriteToBinary(writer);
		let reader = new AscCommon.FT_Stream2(writer.GetData(), writer.GetCurPosition());
		let result = new AscDFH.changesFactory[change.Type](doc);
		result.ReadFromBinary(reader);
		return result;
	}
	function getState(editor)
	{
		return editor.asc_getAttachments().map(function (item) {
			let data = editor.private_getAttachment(item["index"]);
			return [item["name"], item["description"], data && String.fromCharCode.apply(null, data.data)].join("|");
		});
	}
	function createEditable()
	{
		return createApi([
			{name : "a.txt", size : 1, data : toBytes("A"), desc : "first", editable : true},
			{name : "b.txt", size : 1, data : toBytes("B"), editable : true},
			{name : "note.txt", size : 1, data : toBytes("C"), editable : false}
		]);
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
			{"index" : 0, "size" : 2048, "name" : "Urkunde.PDF", "description" : "", "isPdf" : true, "isEditable" : false},
			{"index" : 1, "size" : -1, "name" : "data.xml", "description" : "", "isPdf" : false, "isEditable" : false}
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
		assert.strictEqual(file.canEditAttachments(), false, "no changes");

		file.nativeFile = {
			"getAttachments" : function () {return [{"index" : 0, "size" : 1, "name" : "a"}];},
			"getAttachment"  : function (index) {return "file " + index;}
		};
		assert.strictEqual(file.getAttachments().length, 1, "the list of the engine");
		assert.strictEqual(file.getAttachment(3), "file 3", "the content from the engine");
	});

	QUnit.test("Add, describe, replace and delete, with undo", function (assert)
	{
		let editor = createEditable();
		let before = getState(editor);
		let steps  = [
			function () {return editor.asc_addAttachments([{"name" : "dir/new.pdf", "data" : toBytes(PDF)}, {"name" : "empty.txt", "data" : new Uint8Array(0)}]);},
			function () {return editor.asc_setAttachmentDescription(1, "second");},
			function () {return editor.asc_removeAttachment(0);},
			function () {return editor.asc_setAttachmentDescription("new_id1", "new file");}
		];
		let states = [], history = [];
		let id = 0;
		steps.forEach(function (step) {
			states.push(getState(editor));
			history.push(record(function () {assert.strictEqual(step(), true, "the change is made");}));
		});
		assert.deepEqual(getState(editor), ["b.txt|second|B", "note.txt||C", "new.pdf|new file|" + PDF, "empty.txt||"], "all changes are in the list");

		let after = getState(editor);
		for (let i = history.length - 1; i >= 0; --i)
		{
			history[i].slice().reverse().forEach(function (change) {change.Undo();});
			assert.deepEqual(getState(editor), states[i], "undo step " + i);
		}
		assert.deepEqual(getState(editor), before, "as before");
		history.forEach(function (changes) {changes.forEach(function (change) {change.Redo();});});
		assert.deepEqual(getState(editor), after, "redo");
	});

	QUnit.test("Co-authors and the server get the same files", function (assert)
	{
		let editor = createEditable(), other = createEditable();
		let large  = new Uint8Array(1048576 * 2 + 5).map(function (value, index) {return index % 251;});
		let doc    = other.getPDFDoc();
		let changes = record(function () {
			editor.asc_addAttachments([{"name" : "large.bin", "data" : large}]);
			editor.asc_setAttachmentDescription(0, "Übersetzung");
		});
		assert.strictEqual(changes.length, 5, "three parts, the file and the description");

		// the co-author changes another file at the same time
		record(function () {other.asc_removeAttachment(1);});
		changes.forEach(function (change) {send(change, doc).Load();});
		assert.deepEqual(other.asc_getAttachments().map(function (item) {return item["name"] + "|" + item["description"];}),
			["a.txt|Übersetzung", "note.txt|", "large.bin|"], "the changes of both");
		assert.deepEqual(other.private_getAttachment("new_id1").data, large, "with the complete content");

		changes.slice().reverse().forEach(function (change) {send(change.CreateReverseChange(), doc).Load();});
		assert.deepEqual(other.asc_getAttachments().map(function (item) {return item["name"] + "|" + item["description"];}),
			["a.txt|first", "note.txt|"], "undo for the co-author");

		assert.strictEqual(changes[4].Merge(changes[3]), true, "changes of different files are not merged");
		assert.strictEqual(changes[0].Merge(changes[1]), true, "parts are not merged");
	});

	QUnit.test("What can't be changed", function (assert)
	{
		let editor = createEditable();
		let refuse = function (message, target) {
			let changes = record(function () {
				assert.strictEqual(target.asc_addAttachments([{"name" : "a", "data" : toBytes("1")}]), false, message + ": add");
				assert.strictEqual(target.asc_removeAttachment(0), false, message + ": delete");
				assert.strictEqual(target.asc_setAttachmentDescription(0, "x"), false, message + ": describe");
			});
			assert.strictEqual(changes.length, 0, message + ": no change");
		};
		editor.isView = true;
		refuse("view", editor);
		refuse("old engine", createApi([{name : "a.txt", size : 1, data : toBytes("A"), editable : true}], true));
		refuse("no document", Object.create(api));

		editor.isView = false;
		record(function () {
			assert.strictEqual(editor.asc_removeAttachment(2), false, "a file of an annotation");
			assert.strictEqual(editor.asc_removeAttachment(9), false, "an unknown file");
			editor.maxChangesSize = 3;
			assert.strictEqual(editor.asc_addAttachments([{"name" : "a", "data" : toBytes("1234")}]), false, "a file over the limit of the server");
			assert.strictEqual(editor.asc_addAttachments([]), false, "no file");
			editor.getPDFDoc().IsLocked = true;
			assert.strictEqual(editor.asc_removeAttachment(0), false, "a locked document");
		});
		assert.strictEqual(editor.asc_getAttachments().length, 3, "all files are there");
	});

	// Reads the command the way the engine does (CAttachments::Read)
	function readCommand(memory)
	{
		let data = memory.GetData(), length = memory.GetCurPosition(), pos = 0;
		let view = new DataView(data.buffer, data.byteOffset);
		let readInt = function () {pos += 4; return view.getInt32(pos - 4, true);};
		let readString = function () {
			let count = view.getUint16(pos, true), result = "";
			for (pos += 2; count > 0; --count, pos += 2)
				result += String.fromCharCode(view.getUint16(pos, true));
			return result;
		};
		let result = {block : readInt() === length, type : data[pos++], command : data[pos++], items : []};
		result.inner = readInt() === length - 6;
		for (let count = readInt(); count > 0; --count)
		{
			let item = [readInt(), readInt()], flags = readInt();
			item.push(flags & 1 ? readString() : null, flags & 2 ? readString() : null, null);
			if (flags & 4)
			{
				let size = readInt();
				item[4] = String.fromCharCode.apply(null, data.slice(pos, pos + size));
				pos += size;
			}
			result.items.push(item);
		}
		result.end = pos === length;
		return result;
	}

	QUnit.test("The command for the engine", function (assert)
	{
		let editor = createEditable();
		let attachments = editor.getPDFDoc().attachments;
		let write = function (isRewrite) {
			let memory = new AscCommon.CMemory();
			attachments.WriteToBinary(memory, isRewrite);
			return memory;
		};
		assert.strictEqual(write(false).GetCurPosition(), 0, "nothing without changes");

		record(function () {
			editor.asc_removeAttachment(0);
			editor.asc_setAttachmentDescription(1, "\u00e4 \ud83d\ude00");
			editor.asc_addAttachments([{"name" : "n.pdf", "data" : toBytes(PDF)}, {"name" : "gone.txt", "data" : toBytes("x")}]);
			editor.asc_removeAttachment("new_id3");
		});
		assert.deepEqual(readCommand(write(false)), {
			block : true, type : AscPDF.CommandType.widgetInfo, command : 171, inner : true, end : true,
			items : [
				[0, 0, null, null, null],
				[1, 1, null, "\u00e4 \ud83d\ude00", null],
				[2, -1, "n.pdf", null, PDF]
			]
		}, "only the changes");
		assert.deepEqual(readCommand(write(true)).items, [
			[2, -1, "b.txt", "\u00e4 \ud83d\ude00", "B"],
			[2, -1, "n.pdf", "", PDF]
		], "all files when the document is written as a new file, an annotation keeps its own");

		// the converter of an older engine saves the document without a list of the files
		let list = attachments.Doc.Viewer.file.getAttachments;
		attachments.Doc.Viewer.file.getAttachments = function () {return [];};
		assert.deepEqual(readCommand(write(false)).items, [
			[0, 0, null, null, null],
			[1, 1, null, "\u00e4 \ud83d\ude00", null],
			[2, -1, "n.pdf", null, PDF]
		], "the same changes without a list");
		attachments.Doc.Viewer.file.getAttachments = list;
	});

	QUnit.test("An empty file is kept when the document is written as a new file", function (assert)
	{
		let attachments = createApi([
			{name : "empty.txt", size : 0, data : null, editable : true},
			{name : "broken.txt", size : 5, data : null, editable : true}
		]).getPDFDoc().attachments;
		assert.deepEqual(attachments.GetOperations(true).map(function (item) {return [item.name, item.data.length];}),
			[["empty.txt", 0]], "but not one that can't be read");
	});

	QUnit.test("Content that did not arrive is not written", function (assert)
	{
		let editor = createEditable();
		record(function () {editor.asc_addAttachments([{"name" : "a.bin", "data" : new Uint8Array(1048577)}]);});
		let attachments = editor.getPDFDoc().attachments;
		attachments.contents["id2"].pop();
		assert.strictEqual(editor.asc_saveAttachment("new_id1"), false, "it can't be read");
		assert.deepEqual(attachments.GetOperations(false), [], "nor saved");
	});

	QUnit.test("Open and change a PDF in the desktop app", function (assert)
	{
		const FOLDER = "C:/temp/DE_1/";
		let files = {}, opened = [], blobs = {}, timers = [], waiting = [];
		let onDownload = null, isBroken = false;
		let run = function () {while (waiting.length) waiting.shift()();};
		let old = {timeout : window.setTimeout, desktop : window["AscDesktopEditor"], url : window.URL.createObjectURL, revoke : window.URL.revokeObjectURL, timer : window.setInterval};
		window.URL.createObjectURL = function () {let url = "blob:" + Object.keys(blobs).length; blobs[url] = editor.source; return url;};
		window.URL.revokeObjectURL = function () {};
		window.setTimeout = function (action) {waiting.push(action);};
		window.setInterval = function (action) {timers.push(action); return timers.length;};
		window["AscDesktopEditor"] = {
			"DownloadFiles" : function (urls, paths, callback) {
				let path = paths[0] || FOLDER + "IMG1.tmp", result = {};
				files[path] = blobs[urls[0]];
				result[urls[0]] = path;
				// like the app: one callback for all downloads, deleted after the call
				onDownload = callback;
				waiting.push(function () {onDownload(result); onDownload = null;});
			},
			"RemoveFile"            : function (path) {delete files[path];},
			"openExternalReference" : function (path, onError) {isBroken ? onError(0) : opened.push(path);},
			"loadLocalFile"         : function (path, callback) {callback(files[path]);},
			"getLocalFileSize"      : function (path) {return files[path].length;},
			"IsLocalFileExist"      : function (path) {return !!files[path];}
		};
		let editor = createApi([{name : "Urk: 1?.PDF", size : 9, data : toBytes(PDF), editable : true}]);
		editor.source = toBytes(PDF);
		let path = FOLDER + "Urk_ 1_.pdf";
		try
		{
			assert.strictEqual(editor.asc_openAttachment(0), true, "the file is opened");
			run();
			assert.deepEqual([opened, Object.keys(files)], [[path], [path]], "with a name Windows allows, no other file is left");
			editor.asc_openAttachment(0);
			run();
			assert.deepEqual(opened, [path, path], "again: the same file");
			assert.strictEqual(timers.length, 1, "one timer");

			timers[0]();
			assert.deepEqual(editor.events, [], "no change");

			files[path] = toBytes(PDF + "change");
			timers[0]();
			assert.deepEqual(editor.events, [], "the app may still be writing");
			timers[0]();
			assert.deepEqual(editor.events, [["asc_onAttachmentFileChanged", 0, "Urk: 1?.PDF"]], "the change is reported");
			timers[0]();
			timers[0]();
			assert.strictEqual(editor.events.length, 1, "only once");

			editor.isView = true;
			files[path] = toBytes(PDF + "change 2");
			timers[0]();
			timers[0]();
			assert.strictEqual(editor.events.length, 1, "not while the document can't be changed");
			editor.isView = false;
			timers[0]();
			timers[0]();
			assert.strictEqual(editor.events.length, 2, "but after that");

			record(function () {assert.strictEqual(editor.asc_updateAttachment(0), true, "the change is taken over");});
			assert.deepEqual(getState(editor), ["Urk: 1?.PDF||" + PDF + "change 2"], "the document has the new content");
			record(function () {assert.strictEqual(editor.asc_updateAttachment(0), false, "nothing more to take over");});

			delete files[path];
			timers[0]();
			timers[0]();
			assert.strictEqual(editor.events.length, 2, "a deleted file is no change");

			isBroken = true;
			editor.asc_openAttachment(0);
			run();
			assert.deepEqual(editor.events[2], ["asc_onAttachmentOpenError"], "the app can't open the file");
		}
		finally
		{
			window["AscDesktopEditor"] = old.desktop;
			window.URL.createObjectURL = old.url;
			window.URL.revokeObjectURL = old.revoke;
			window.setInterval = old.timer;
			window.setTimeout = old.timeout;
		}
	});

	QUnit.test("Names for files on the disk", function (assert)
	{
		let getLocalName = AscPDF.CDesktopAttachments.getLocalName;
		assert.strictEqual(getLocalName("Übersetzung.pdf"), "Übersetzung.pdf", "letters stay");
		assert.strictEqual(getLocalName("a<b>|c*.pdf"), "a_b__c_.pdf", "forbidden characters");
		assert.strictEqual(getLocalName("con.pdf"), "_con.pdf", "the name of a device");
		assert.strictEqual(getLocalName("...pdf"), "attachment.pdf", "no name");
		assert.strictEqual(getLocalName(new Array(300).join("x") + ".pdf").length, 104, "not too long");
	});
});
