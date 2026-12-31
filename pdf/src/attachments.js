/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * Changes of the files embedded in a PDF. The files in the document itself are never touched: this keeps what was
 * added, deleted, described or replaced since the document was opened, and writes it when the document is saved.
 */
(function(window)
{
	// The content is a change in the history and is sent to the co-authors in parts, as inserted pages
	const PART_SIZE = 1048576;

	const ACTION_DELETE = 0;
	const ACTION_EDIT   = 1;
	const ACTION_ADD    = 2;

	const FLAG_NAME        = 1;
	const FLAG_DESCRIPTION = 2;
	const FLAG_DATA        = 4;

	/**
	 * @constructor
	 */
	function CPdfAttachments(oDoc)
	{
		this.Doc = oDoc;
		// A file of the document has the index the engine gives it as key, a new file an id.
		// The value: {deleted, name, description, content (key in this.contents), size}
		this.changes  = {};
		this.contents = {};
		this.needUpdate = false;
	}
	CPdfAttachments.prototype.HasChanges = function()
	{
		return Object.keys(this.changes).length > 0;
	};
	CPdfAttachments.prototype.GetChange = function(key)
	{
		return Object.prototype.hasOwnProperty.call(this.changes, key) ? this.changes[key] : null;
	};
	CPdfAttachments.prototype.ApplyChange = function(key, oChange)
	{
		if (oChange)
			this.changes[key] = oChange;
		else
			delete this.changes[key];
		this.needUpdate = true;
	};
	CPdfAttachments.prototype.UpdateInterface = function()
	{
		if (!this.needUpdate)
			return;
		this.needUpdate = false;
		this.Doc.Api.sendEvent("asc_onAttachmentsUpdate", this.Doc.Api.asc_getAttachments());
	};
	/**
	 * The files as they are after the changes
	 * @returns {{index: (number|string), size: number, name: string, description: string, editable: boolean}[]}
	 */
	CPdfAttachments.prototype.GetList = function()
	{
		let t = this;
		let arrResult = [];
		let oOriginal = {};
		this.Doc.Viewer.file.getAttachments().forEach(function(oItem) {
			let oChange = t.GetChange("" + oItem["index"]);
			oOriginal[oItem["index"]] = true;
			if (oChange && oChange["deleted"])
				return;
			let hasContent = !!(oChange && oChange["content"]);
			arrResult.push({
				index       : oItem["index"],
				size        : hasContent ? oChange["size"] : oItem["size"],
				name        : oItem["name"],
				description : oChange && undefined !== oChange["description"] ? oChange["description"] : oItem["desc"] || "",
				editable    : true === oItem["editable"]
			});
		});
		Object.keys(this.changes).forEach(function(key) {
			let oChange = t.changes[key];
			if (oOriginal[key] || oChange["deleted"] || undefined === oChange["name"])
				return;
			arrResult.push({
				index       : key,
				size        : oChange["size"],
				name        : oChange["name"],
				description : oChange["description"] || "",
				editable    : true
			});
		});
		return arrResult;
	};
	CPdfAttachments.prototype.GetItem = function(index)
	{
		return this.GetList().find(function(oItem) {
			return oItem.index === index;
		}) || null;
	};
	/**
	 * @returns {?Uint8Array} null if the file can't be read
	 */
	CPdfAttachments.prototype.GetData = function(index)
	{
		let oChange = this.GetChange("" + index);
		if (oChange && oChange["content"])
			return this.private_GetContent(oChange["content"], oChange["size"]);
		return "number" === typeof index ? this.Doc.Viewer.file.getAttachment(index) : null;
	};
	CPdfAttachments.prototype.private_GetContent = function(id, nSize)
	{
		let arrParts = this.contents[id] || [];
		let aResult  = new Uint8Array(nSize);
		let nPos     = 0;
		for (let i = 0; i < arrParts.length; ++i)
		{
			if (!arrParts[i] || nPos + arrParts[i].length > nSize)
				return null;
			aResult.set(arrParts[i], nPos);
			nPos += arrParts[i].length;
		}
		return nPos === nSize ? aResult : null;
	};
	CPdfAttachments.prototype.private_AddContent = function(aData)
	{
		let id = AscCommon.g_oIdCounter.Get_NewId();
		this.contents[id] = [];
		for (let nPart = 0; nPart * PART_SIZE < aData.length; ++nPart)
		{
			let aPart = aData.slice(nPart * PART_SIZE, (nPart + 1) * PART_SIZE);
			AscCommon.History.Add(new CChangesPDFDocumentAttachmentContent(this.Doc, id, nPart, aPart));
			this.contents[id][nPart] = aPart;
		}
		return id;
	};
	CPdfAttachments.prototype.private_Change = function(key, oNew)
	{
		AscCommon.History.Add(new CChangesPDFDocumentAttachment(this.Doc, key, this.GetChange(key), oNew));
		this.ApplyChange(key, oNew);
	};
	CPdfAttachments.prototype.private_Merge = function(index, oProps)
	{
		this.private_Change("" + index, Object.assign({}, this.GetChange("" + index), oProps));
	};
	CPdfAttachments.prototype.Add = function(sName, aData)
	{
		let key = "new_" + AscCommon.g_oIdCounter.Get_NewId();
		this.private_Change(key, {"name" : sName, "content" : this.private_AddContent(aData), "size" : aData.length});
		return key;
	};
	CPdfAttachments.prototype.Remove = function(index)
	{
		this.private_Change("" + index, "number" === typeof index ? {"deleted" : true} : null);
	};
	CPdfAttachments.prototype.SetDescription = function(index, sDescription)
	{
		this.private_Merge(index, {"description" : sDescription});
	};
	CPdfAttachments.prototype.SetData = function(index, aData)
	{
		this.private_Merge(index, {"content" : this.private_AddContent(aData), "size" : aData.length});
	};
	/**
	 * What the engine has to do, as {action, index, name, description, data}
	 * @param {boolean} isRewrite the document is written as a new file, which does not take over the embedded files
	 */
	CPdfAttachments.prototype.GetOperations = function(isRewrite)
	{
		let t = this;
		if (isRewrite)
		{
			return this.GetList().filter(function(oItem) {
				// a file of an annotation is written with the annotation
				return oItem.editable;
			}).map(function(oItem) {
				return {action : ACTION_ADD, index : -1, name : oItem.name, description : oItem.description, data : t.GetData(oItem.index) || (0 === oItem.size ? new Uint8Array(0) : null)};
			}).filter(function(oOperation) {
				return !!oOperation.data;
			});
		}

		let arrResult = [];
		Object.keys(this.changes).forEach(function(key) {
			let oChange = t.changes[key];
			// Not from the list of the engine: the converter saves the document too, and an older one has no list
			let isOriginal = /^\d+$/.test(key);
			if (oChange["deleted"])
			{
				isOriginal && arrResult.push({action : ACTION_DELETE, index : parseInt(key)});
				return;
			}
			let aData = oChange["content"] ? t.private_GetContent(oChange["content"], oChange["size"]) : undefined;
			// not complete: rather leave the file as it was than write a damaged one
			if (null === aData || (!isOriginal && (!aData || undefined === oChange["name"])))
				return;
			arrResult.push({
				action      : isOriginal ? ACTION_EDIT : ACTION_ADD,
				index       : isOriginal ? parseInt(key) : -1,
				name        : isOriginal ? undefined : oChange["name"],
				description : oChange["description"],
				data        : aData
			});
		});
		return arrResult;
	};
	/**
	 * Writes a command for the engine. An older engine skips it.
	 */
	CPdfAttachments.prototype.WriteToBinary = function(oMemory, isRewrite)
	{
		let arrOperations = this.GetOperations(isRewrite);
		if (!arrOperations.length)
			return;

		let nStartPos = oMemory.GetCurPosition();
		oMemory.Skip(4);
		// a block of commands for the document and not for a page
		oMemory.WriteByte(AscPDF.CommandType.widgetInfo);
		oMemory.WriteByte(AscCommon.CommandType.ctAttachments);
		let nCommandPos = oMemory.GetCurPosition();
		oMemory.Skip(4);

		oMemory.WriteLong(arrOperations.length);
		arrOperations.forEach(function(oOperation) {
			let hasName        = undefined !== oOperation.name;
			let hasDescription = undefined !== oOperation.description;
			let hasData        = undefined !== oOperation.data;
			oMemory.WriteLong(oOperation.action);
			oMemory.WriteLong(oOperation.index);
			oMemory.WriteLong((hasName ? FLAG_NAME : 0) | (hasDescription ? FLAG_DESCRIPTION : 0) | (hasData ? FLAG_DATA : 0));
			hasName && oMemory.WriteString(oOperation.name);
			hasDescription && oMemory.WriteString(oOperation.description);
			if (hasData)
			{
				oMemory.WriteLong(oOperation.data.length);
				oMemory.WriteBuffer(oOperation.data, 0, oOperation.data.length);
			}
		});

		let nEndPos = oMemory.GetCurPosition();
		oMemory.Seek(nCommandPos);
		oMemory.WriteLong(nEndPos - nCommandPos);
		oMemory.Seek(nStartPos);
		oMemory.WriteLong(nEndPos - nStartPos);
		oMemory.Seek(nEndPos);
	};

	/**
	 * One embedded file was added, deleted or changed
	 * @constructor
	 * @extends {AscDFH.CChangesBaseProperty}
	 */
	function CChangesPDFDocumentAttachment(Class, sKey, Old, New, Color)
	{
		AscDFH.CChangesBaseProperty.call(this, Class, Old, New, Color);
		this.Key = sKey;
	}
	CChangesPDFDocumentAttachment.prototype = Object.create(AscDFH.CChangesBaseProperty.prototype);
	CChangesPDFDocumentAttachment.prototype.constructor = CChangesPDFDocumentAttachment;
	CChangesPDFDocumentAttachment.prototype.Type = AscDFH.historyitem_Pdf_Document_Attachment;
	CChangesPDFDocumentAttachment.prototype.private_SetValue = function(oValue)
	{
		this.Class.attachments.ApplyChange(this.Key, oValue);
	};
	CChangesPDFDocumentAttachment.prototype.CreateReverseChange = function()
	{
		return new CChangesPDFDocumentAttachment(this.Class, this.Key, this.New, this.Old, this.Color);
	};
	CChangesPDFDocumentAttachment.prototype.Merge = function(oChange)
	{
		// changes of different files are independent
		if (oChange.Class !== this.Class || oChange.Type !== this.Type || oChange.Key !== this.Key)
			return true;
		this.New = oChange.New;
		return false;
	};
	CChangesPDFDocumentAttachment.prototype.WriteToBinary = function(Writer)
	{
		Writer.WriteString2(this.Key);
		Writer.WriteString2(JSON.stringify(this.Old || null));
		Writer.WriteString2(JSON.stringify(this.New || null));
	};
	CChangesPDFDocumentAttachment.prototype.ReadFromBinary = function(Reader)
	{
		this.Key = Reader.GetString2();
		this.Old = JSON.parse(Reader.GetString2());
		this.New = JSON.parse(Reader.GetString2());
	};

	/**
	 * A part of the content of an embedded file. The content is used only when a CChangesPDFDocumentAttachment names
	 * it, so it can stay in memory after an undo.
	 * @constructor
	 * @extends {AscDFH.CChangesBaseProperty}
	 */
	function CChangesPDFDocumentAttachmentContent(Class, sId, nPart, aData, Color)
	{
		AscDFH.CChangesBaseProperty.call(this, Class, null, aData, Color);
		this.ContentId = sId;
		this.Part      = nPart;
	}
	CChangesPDFDocumentAttachmentContent.prototype = Object.create(AscDFH.CChangesBaseProperty.prototype);
	CChangesPDFDocumentAttachmentContent.prototype.constructor = CChangesPDFDocumentAttachmentContent;
	CChangesPDFDocumentAttachmentContent.prototype.Type = AscDFH.historyitem_Pdf_Document_Attachment_Content;
	CChangesPDFDocumentAttachmentContent.prototype.Undo = function() {};
	CChangesPDFDocumentAttachmentContent.prototype.private_SetValue = function(aData)
	{
		if (!aData || !aData.length)
			return;
		let oContents = this.Class.attachments.contents;
		if (!oContents[this.ContentId])
			oContents[this.ContentId] = [];
		oContents[this.ContentId][this.Part] = aData;
	};
	CChangesPDFDocumentAttachmentContent.prototype.CreateReverseChange = function()
	{
		return new CChangesPDFDocumentAttachmentContent(this.Class, this.ContentId, this.Part, new Uint8Array(0), this.Color);
	};
	CChangesPDFDocumentAttachmentContent.prototype.Merge = function()
	{
		return true;
	};
	CChangesPDFDocumentAttachmentContent.prototype.WriteToBinary = function(Writer)
	{
		Writer.WriteString2(this.ContentId);
		Writer.WriteLong(this.Part);
		Writer.WriteLong(this.New.length);
		Writer.WriteBuffer(this.New, 0, this.New.length);
	};
	CChangesPDFDocumentAttachmentContent.prototype.ReadFromBinary = function(Reader)
	{
		this.ContentId = Reader.GetString2();
		this.Part      = Reader.GetLong();
		// a copy: the buffer belongs to the reader
		this.New       = new Uint8Array(Reader.GetBuffer(Reader.GetLong()));
	};

	/**
	 * Embedded PDFs that are open in a tab of their own in the desktop app. They are files in the folder of the app for
	 * temporary files. When one is changed and saved there, the editor can put it into the document again.
	 * @constructor
	 */
	function CDesktopAttachments(oApi)
	{
		this.Api     = oApi;
		this.Desktop = window["AscDesktopEditor"];
		this.Files   = {}; // by index: {path, data (as in the document), changed, size (at the last check)}
		this.Timer   = null;
	}
	CDesktopAttachments.CHECK_INTERVAL = 2000;
	CDesktopAttachments.isSupported = function()
	{
		let oDesktop = window["AscDesktopEditor"];
		return !!oDesktop && ["DownloadFiles", "RemoveFile", "openExternalReference", "loadLocalFile", "getLocalFileSize", "IsLocalFileExist"].every(function(sName) {
			return !!oDesktop[sName];
		});
	};
	CDesktopAttachments.getLocalName = function(sName)
	{
		// not allowed on Windows: these characters, a dot or space at the end and the names of devices
		let sBase = sName.replace(/\.pdf$/i, "").replace(/[<>:"|?*\\\/]/g, "_").replace(/[. ]+$/, "").slice(0, 100) || "attachment";
		return (/^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(sBase) ? "_" : "") + sBase + ".pdf";
	};
	CDesktopAttachments.prototype.Open = function(index, sName, aData)
	{
		let t     = this;
		let oFile = this.Files[index];
		if (oFile && isEqualData(oFile.data, aData) && this.Desktop["IsLocalFileExist"](oFile.path))
		{
			this.private_Show(oFile.path);
			return;
		}

		let sUrl = window.URL.createObjectURL(new Blob([aData], {type : "application/pdf"}));
		let onError = function() {
			window.URL.revokeObjectURL(sUrl);
			t.Api.sendEvent("asc_onAttachmentOpenError");
		};
		// Without a path the app chooses a name in its folder for temporary files, that tells the folder
		this.private_Download(sUrl, [], function(sTemp) {
			if (!sTemp)
				return onError();
			t.Desktop["RemoveFile"](sTemp);

			let sFolder = sTemp.slice(0, Math.max(sTemp.lastIndexOf("/"), sTemp.lastIndexOf("\\")) + 1);
			let sLocal  = CDesktopAttachments.getLocalName(sName);
			let sPath   = sFolder + sLocal;
			for (let i = 2; t.Desktop["IsLocalFileExist"](sPath); ++i)
				sPath = sFolder + sLocal.replace(/\.pdf$/, " (" + i + ").pdf");

			t.private_Download(sUrl, [sPath], function(sSaved) {
				if (!sSaved)
					return onError();
				window.URL.revokeObjectURL(sUrl);
				t.Files[index] = {path : sPath, data : aData, changed : null, size : aData.length};
				t.private_Show(sPath);
				if (null === t.Timer)
					t.Timer = setInterval(function() {t.Check();}, CDesktopAttachments.CHECK_INTERVAL);
			});
		});
	};
	CDesktopAttachments.prototype.private_Download = function(sUrl, aPaths, fCallback)
	{
		this.Desktop["DownloadFiles"]([sUrl], aPaths, function(oPaths) {
			// The app keeps one callback and deletes it after this call: a download that starts in here would lose its own
			setTimeout(function() {
				fCallback(oPaths ? oPaths[sUrl] : null);
			}, 0);
		});
	};
	CDesktopAttachments.prototype.private_Show = function(sPath)
	{
		let t = this;
		// called only when the file can't be opened, with 0
		this.Desktop["openExternalReference"](sPath, function() {
			t.Api.sendEvent("asc_onAttachmentOpenError");
		});
	};
	/**
	 * Looks for files that were saved in their own tab
	 */
	CDesktopAttachments.prototype.Check = function()
	{
		// asks only when the answer can be used
		if (!this.Api.asc_canEditAttachments())
			return;
		let t = this;
		Object.keys(this.Files).forEach(function(key) {
			let oFile = t.Files[key];
			let nSize = t.Desktop["IsLocalFileExist"](oFile.path) ? t.Desktop["getLocalFileSize"](oFile.path) : 0;
			// a size that still changes: the app is writing the file
			let isStable = nSize === oFile.size;
			oFile.size = nSize;
			let aKnown = oFile.changed || oFile.data;
			// saving a PDF adds to it, so the size is different after each change
			if (!nSize || !isStable || nSize === aKnown.length)
				return;
			t.Desktop["loadLocalFile"](oFile.path, function(aData) {
				aData = aData ? new Uint8Array(aData) : null;
				if (!aData || aData.length !== nSize || isEqualData(aData, oFile.changed || oFile.data))
					return;
				let index = /^\d+$/.test(key) ? parseInt(key) : key;
				let oItem = t.Api.asc_getAttachments().find(function(oItem) {
					return oItem["index"] === index && oItem["isEditable"];
				});
				if (!oItem)
					return;
				oFile.changed = aData;
				t.Api.sendEvent("asc_onAttachmentFileChanged", index, oItem["name"]);
			});
		});
	};
	CDesktopAttachments.prototype.GetChangedData = function(index)
	{
		let oFile = this.Files[index];
		return oFile ? oFile.changed : null;
	};
	CDesktopAttachments.prototype.SetUpdated = function(index)
	{
		let oFile = this.Files[index];
		oFile.data    = oFile.changed;
		oFile.changed = null;
	};
	function isEqualData(aData1, aData2)
	{
		if (aData1.length !== aData2.length)
			return false;
		for (let i = 0; i < aData1.length; ++i)
		{
			if (aData1[i] !== aData2[i])
				return false;
		}
		return true;
	}

	AscDFH.changesFactory[AscDFH.historyitem_Pdf_Document_Attachment]         = CChangesPDFDocumentAttachment;
	AscDFH.changesFactory[AscDFH.historyitem_Pdf_Document_Attachment_Content] = CChangesPDFDocumentAttachmentContent;

	window["AscPDF"].CPdfAttachments     = CPdfAttachments;
	window["AscPDF"].CDesktopAttachments = CDesktopAttachments;
})(window);
