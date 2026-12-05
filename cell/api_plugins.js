/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

(function (window, undefined) {
	/**
	 * Base class.
	 * @global
	 * @class
	 * @name Api
	 */

	var Api = window["Asc"]["spreadsheet_api"];

	/**
	 * @typedef {Object} comment
	 * Comment object.
	 * @property {string} Id - The comment ID.
	 * @property {CommentData} Data - An object which contains the comment data.
	 * @see office-js-api/Examples/Plugins/{Editor}/Enumeration/comment.js
	 */
	
	/**
	 * @typedef {Object} CommentData
	 * The comment data.
	 * @property {string} UserName - The comment author.
	 * @property {string} QuoteText - The quote comment text.
	 * @property {string} Text - The comment text.
	 * @property {string} Time - The time when the comment was posted (in milliseconds).
	 * @property {boolean} Solved - Specifies if the comment is resolved (**true**) or not (**false**).
	 * @property {CommentData[]} Replies - An array containing the comment replies represented as the *CommentData* object.
	 * @see office-js-api/Examples/Plugins/{Editor}/Enumeration/CommentData.js
	 */

	/**
	 * Adds a comment to the workbook.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias AddComment
	 * @param {CommentData}  oCommentData - An object which contains the comment data.
	 * @return {string | null} - The comment ID in the string format or null if the comment cannot be added.
	 * @since 7.3.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/AddComment.js
	 */
	Api.prototype["pluginMethod_AddComment"] = function (oCommentData) {
		if (!oCommentData)
			return null;

		let oAscCD = new Asc.asc_CCommentData();
		oAscCD.ReadFromSimpleObject(oCommentData);

		this.asc_addComment(oAscCD);

		if (oAscCD.nId)
			return oAscCD.nId;

		return null;
	};

	/**
	 * Changes the specified comment.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias ChangeComment
	 * @param {string} sId - The comment ID.
	 * @param {CommentData} oCommentData - An object which contains the new comment data.
	 * @return {boolean}
	 * @since 7.3.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/ChangeComment.js
	 */
	Api.prototype["pluginMethod_ChangeComment"] = function (sId, oCommentData) {
		if (!oCommentData)
			return false;
		var oSourceComm = this.wb.cellCommentator.findComment(sId);
		if (!oSourceComm)
			return false;

		let oAscCD = oSourceComm;
		oAscCD.ReadFromSimpleObject(oCommentData);

		this.asc_changeComment(sId, oAscCD);
		return true;
	};

	/**
	 * Removes the specified comments.
	 * @param {string[]} arrIds - An array which contains the IDs of the specified comments.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias RemoveComments
	 * @since 7.3.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/RemoveComments.js
	 */
	Api.prototype["pluginMethod_RemoveComments"] = function (arrIds) {
		for (let comm in arrIds) {
			if (arrIds.hasOwnProperty(comm)) {
				this.asc_removeComment(arrIds[comm]);
			}
		}

	};

	/**
	 * Returns all the comments from the document.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias GetAllComments
	 * @returns {comment[]} - An array of comment objects containing the comment data.
	 * @since 8.1.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/GetAllComments.js
	 */
	Api.prototype["pluginMethod_GetAllComments"] = function()
	{
		const arrResult = [];

		for (let index = 0; index < this.wbModel.aComments.length; index++) {
			const oComment = this.wbModel.aComments[index];
			arrResult.push({"Id" : oComment.asc_getId(), "Data" : oComment.ConvertToSimpleObject()});
		}

		for(let nWS = 0; nWS < this.wbModel.aWorksheets.length; nWS++) {
			const sheet = this.wbModel.aWorksheets[nWS];
			for (let i = 0; i < sheet.aComments.length; i++) {
				const oComment = sheet.aComments[i];
				arrResult.push({"Id" : oComment.asc_getId(), "Data" : oComment.ConvertToSimpleObject()});
			}

		}
		return arrResult;
	};

	/**
	 * Removes the OLE object from the workbook by its internal ID.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias RemoveOleObject
	 * @param {string} internalId - The OLE object identifier which is used to work with OLE object added to the worksheet.
	 * @since 9.1.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/RemoveOleObject.js
	 */
	Api.prototype["pluginMethod_RemoveOleObject"] = function (internalId) {
		if (this.wbModel) this.wbModel.RemoveDrawingObjectById(internalId);
	};

	const customFunctionsStorageId = "cell-custom-functions-library";
	AscCommon.customFunctionsStorageId = customFunctionsStorageId;

	function isCustomFunctionGuid(guid)
	{
		return "string" === typeof guid && "" !== guid;
	}
	/**
	 * What identifies an entry of a list of custom functions between GetCustomFunctions and
	 * SetCustomFunctions: its guid, else its name (null for an entry with neither).
	 * @returns {?string}
	 */
	function getCustomFunctionKey(item)
	{
		if (!item || "object" !== typeof item)
			return null;
		if (isCustomFunctionGuid(item["guid"]))
			return "g:" + item["guid"];
		if ("string" === typeof item["name"] && "" !== item["name"])
			return "n:" + item["name"];
		return null;
	}
	/**
	 * Lists taken one after another (the macros dialog, then a plugin) before a SetCustomFunctions
	 * share one record of what was handed out: SetCustomFunctions cannot tell which of them it gets.
	 * An entry goes back where any of them took it from; a function of the document or of the user
	 * missing in the list is removed only when every one of them showed it.
	 * @returns {Object} {isDocument, doc: listKey -> {documentKey, name, value}, remove: listKeys,
	 *     user: keys, isAllUser, used}
	 */
	function mergeCustomFunctionsShown(previous, shown)
	{
		let remove = Object.create(null);
		for (let key in shown.doc)
			remove[key] = true;
		shown.remove = remove;
		shown.used = false;
		if (!previous || previous.used)
			return shown;

		let merged = {
			isDocument : previous.isDocument || shown.isDocument,
			doc        : Object.create(null),
			remove     : Object.create(null),
			user       : Object.create(null),
			isAllUser  : previous.isAllUser && shown.isAllUser,
			used       : false
		};
		let key;
		for (key in shown.doc)
			merged.doc[key] = shown.doc[key];
		for (key in previous.doc)
			merged.doc[key] = previous.doc[key]; // compared with what the earliest list showed
		for (key in previous.remove)
		{
			if (key in remove)
				merged.remove[key] = true;
		}
		for (key in previous.user)
		{
			if (key in shown.user)
				merged.user[key] = true;
		}
		return merged;
	}
	function getCustomFunctionsArray(obj)
	{
		return (obj && "object" === typeof obj && Array.isArray(obj["macrosArray"])) ? obj["macrosArray"] : [];
	}

	Api.prototype.registerCustomFunctionsLibrary = function(obj, isNotUpdate)
	{
		// DISABLE FOR NATIVE VERSION
		if (window["NATIVE_EDITOR_ENJINE"])
		{
			if (!window.localStorage)
			{
				window.localStorage = {};
				window.localStorage.getItem = function(key) { return this[key]; };
				window.localStorage.setItem = function(key, value) { this[key] = value; };
			}
		}

		if (undefined === obj)
			obj = AscCommon.getLocalStorageItem(customFunctionsStorageId);

		// The functions a document carries are code from the document. They load
		// only after the user allowed its macros; the user's own library loads
		// either way.
		if (this.isDocumentCustomFunctionsAllowed())
			obj = AscCommonExcel.mergeCustomFunctions(obj, true);
		else
			obj = AscCommonExcel.safeJsonParse(obj);

		if (!obj)
		{
			// nothing to load: drop what an earlier call registered
			if (this.clearCustomFunctions())
				this.recalculateCustomFunctions(isNotUpdate);
			return;
		}

		this.clearCustomFunctions();

		let arr = obj["macrosArray"];
		if (arr)
		{
			for (let i = 0, len = arr.length; i < len; i++)
			{
				AscCommon.safePluginEval(arr[i]["value"]);
			}
		}

		this.recalculateCustomFunctions(isNotUpdate);
	};

	Api.prototype.hasDocumentCustomFunctions = function()
	{
		let obj = this.wbModel && AscCommonExcel.safeJsonParse(this.wbModel.fileCustomFunctions);
		let arr = obj && obj["macrosArray"];
		return !!(arr && arr.length > 0);
	};
	Api.prototype.isDocumentCustomFunctionsAllowed = function()
	{
		// never in the converter
		if (window["NATIVE_EDITOR_ENJINE"])
			return false;

		return true === this.documentCustomFunctionsAllowed;
	};
	/**
	 * The user allowed the macros of this document (see baseEditorsApi.asc_runAutostartMacroses).
	 */
	Api.prototype.onDocumentMacrosAllowed = function()
	{
		if (this.documentCustomFunctionsAllowed)
			return;

		this.documentCustomFunctionsAllowed = true;
		if (this.hasDocumentCustomFunctions())
			this.registerCustomFunctionsLibrary();
	};

	/**
	 * The functions the document carries, as JSON text ("" when it carries none).
	 * @returns {string}
	 */
	Api.prototype.getDocumentCustomFunctionsString = function()
	{
		let obj = this.wbModel && AscCommonExcel.safeJsonParse(this.wbModel.fileCustomFunctions);
		return (obj && "object" === typeof obj) ? JSON.stringify(obj) : "";
	};
	/**
	 * Changes the functions the document carries as a change of the document: it can be undone,
	 * goes to the other editors and is saved with the document. The user's own library is not
	 * touched here.
	 * @param {?Object} obj - the new functions of the document ({"macrosArray": [...]}) or null
	 * @returns {boolean} whether the document's functions changed
	 */
	Api.prototype.changeDocumentCustomFunctions = function(obj)
	{
		if (!this.wbModel)
			return false;

		let from = this.getDocumentCustomFunctionsString();
		let to   = obj ? JSON.stringify(obj) : "";
		if (from === to)
			return false;

		let History = AscCommon.History;
		if (History.Is_On())
		{
			// its own point (or the running one inside a transaction), also for plugin methods:
			// a change of the document has to reach the other editors and the saved file
			History.Create_NewPoint();
			History.Add(AscCommonExcel.g_oUndoRedoWorkbook, AscCH.historyitem_Workbook_SetDocumentCustomFunctions,
				null, null, new AscCommonExcel.UndoRedoData_FromTo(from, to));
		}

		this.wbModel.fileCustomFunctions = obj ? JSON.parse(to) : null;
		return true;
	};

	/**
	 * Adds a library of custom functions (see the builder method Api.AddCustomFunctionLibrary).
	 * Whoever calls it is code that already runs in the editor (a macro, a document's function,
	 * a plugin command, a builder script), so the library becomes a function of the document and
	 * is saved with it. The user's own library is not changed here: it changes only through the
	 * macros dialog or the plugin method SetCustomFunctions.
	 * @param {string} sName
	 * @param {Function} Func
	 */
	Api.prototype.addCustomFunctionsLibrary = function(sName, Func)
	{
		if (!this.wbModel || "function" !== typeof Func)
			return;

		let libraryString = "(" + Func.toString() + ")()";

		// a copy: the model changes through changeDocumentCustomFunctions only
		let current = AscCommonExcel.safeJsonParse(this.getDocumentCustomFunctionsString());
		if (!current || "object" !== typeof current)
			current = {};
		if (!Array.isArray(current["macrosArray"]))
			current["macrosArray"] = [];

		let arr = current["macrosArray"];
		let isChanged = false;
		for (let i = 0, len = arr.length; i < len; i++)
		{
			if (arr[i] && arr[i]["name"] === sName)
			{
				isChanged = true;
				arr[i]["value"] = libraryString;
			}
		}
		if (!isChanged)
		{
			arr.push({
				"name"  : sName,
				"value" : libraryString
			});
		}
		this.changeDocumentCustomFunctions(current);

		// Load only the new library: the caller runs already, so its library may load. The
		// other functions of the document load when the user allows its macros (and are
		// loaded already if the user did); evaluating them again here would also run the
		// caller again.
		AscCommon.safePluginEval(libraryString);
		this.recalculateCustomFunctions();
	};

	/**
	 * Returns a library of local custom functions.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias GetCustomFunctions
	 * @return {string} A library of custom functions in JSON format.
	 * @since 8.1.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/GetCustomFunctions.js
	 */
	Api.prototype["pluginMethod_GetCustomFunctions"] = function()
	{
		try
		{
			let res = window.localStorage.getItem(customFunctionsStorageId);
			let stored = AscCommonExcel.safeJsonParse(res);
			let storedArr = getCustomFunctionsArray(stored);

			// what is handed out here decides in SetCustomFunctions where each entry goes back to
			let shown = {isDocument : false, doc : Object.create(null), user : Object.create(null), isAllUser : true};
			// every key handed out as a function of a document in this session, also of a file
			// opened before (refresh, version history): a list that comes back with such a key
			// never puts that entry into the user's library
			if (!this.customFunctionsHandedOut)
				this.customFunctionsHandedOut = Object.create(null);
			let handedOut = this.customFunctionsHandedOut;
			// every key listed as the user's own in this session: a list taken earlier may still
			// carry it, so a function of a document with that key is listed under another guid
			if (!this.customFunctionsListedAsUser)
				this.customFunctionsListedAsUser = Object.create(null);
			let listedAsUser = this.customFunctionsListedAsUser;

			let documentArr = [];
			// a document's functions are shown (and so can be changed) only after the user
			// allowed the macros of this document
			if (this.isDocumentCustomFunctionsAllowed())
			{
				shown.isDocument = true;
				documentArr = getCustomFunctionsArray(AscCommonExcel.safeJsonParse(this.getDocumentCustomFunctionsString()));
			}

			let resArr = [], documentNames = Object.create(null), documentKeys = Object.create(null);
			for (let i = 0; i < documentArr.length; i++)
			{
				let item = documentArr[i];
				let documentKey = getCustomFunctionKey(item);
				if (!documentKey || !item["name"] || documentKey in documentKeys)
					continue; // nameless entries and a second entry with the same key stay as they are

				documentKeys[documentKey] = true;
				documentNames[item["name"]] = true;
				let shownItem = Object.assign({}, item);
				if (!isCustomFunctionGuid(shownItem["guid"]) || documentKey in listedAsUser)
				{
					// a guid of the list only (without a guid of its own, or its guid was listed
					// as the user's): the dialog keeps it across a rename; the same one for every
					// list while this file is open, so that a list taken earlier (the dialog,
					// while a plugin takes one) still matches; not after a rename to a name that
					// more than one function has, or that another entry of the list stands for:
					// then the next list gets a new one (see updateCustomFunctionsShown)
					if (!this.customFunctionsListGuids)
						this.customFunctionsListGuids = Object.create(null);
					if (!(documentKey in this.customFunctionsListGuids))
						this.customFunctionsListGuids[documentKey] = AscCommon.CreateGUID();
					shownItem["guid"] = this.customFunctionsListGuids[documentKey];
				}
				let listKey = getCustomFunctionKey(shownItem);
				shown.doc[listKey] = {documentKey : documentKey, name : item["name"], value : item["value"]};
				handedOut[listKey] = true;
				resArr.push(shownItem);
			}

			// the user's own entries, except the ones a function of the document hides and the ones
			// that share a key with a function handed out as the document's (they stay stored)
			let isHidden = false, userArr = [];
			for (let i = 0; i < storedArr.length; i++)
			{
				let item = storedArr[i];
				let key = getCustomFunctionKey(item);
				if (key && (key in handedOut || key in documentKeys))
				{
					isHidden = true;
					continue;
				}
				if (0 !== resArr.length && (!key || !item["name"] || item["name"] in documentNames))
				{
					isHidden = true;
					continue;
				}
				if (key)
				{
					shown.user[key] = true;
					listedAsUser[key] = true;
				}
				userArr.push(item);
			}

			if (0 !== resArr.length)
				shown.isAllUser = false;
			this.customFunctionsShown = mergeCustomFunctionsShown(this.customFunctionsShown, shown);

			if (0 !== resArr.length)
				return JSON.stringify({"macrosArray" : resArr.concat(userArr)});
			if (!isHidden)
				return res ? res : "";
			// entries without a key are in the list
			let userObj = Object.assign({}, stored);
			userObj["macrosArray"] = userArr;
			return JSON.stringify(userObj);
		}
		catch (err)
		{
		}
		return "";
	};

	/**
	 * Updates a library of local custom functions.
	 * @memberof Api
	 * @typeofeditors ["CSE"]
	 * @alias SetCustomFunctions
	 * @param {string} jsonString - A library of custom functions in JSON format.
	 * @since 8.1.0
	 * @see office-js-api/Examples/Plugins/{Editor}/Api/Methods/SetCustomFunctions.js
	 */
	Api.prototype["pluginMethod_SetCustomFunctions"] = function(jsonString)
	{
		this.SetCustomFunctions(jsonString);
	};

	//------------------------------------------------------------export--------------------------------------------------
	window['AscCommon']                             = window['AscCommon'] || {};
	window["AscCommon"].customFunctionsStorageId    = customFunctionsStorageId;
	window["AscCommon"].getCustomFunctionKey        = getCustomFunctionKey;
	window["AscCommon"].getCustomFunctionsArray     = getCustomFunctionsArray;

})(window);


