/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	let logicDocument = AscTest.CreateLogicDocument();

	// undo of a comment change tells the interface about it, the test editor has no interface
	if (!editor.sync_ChangeCommentData)
		editor.sync_ChangeCommentData = function() {};

	function createCommentData(userName, text)
	{
		let data = new AscCommon.CCommentData();
		data.m_sText     = text;
		data.m_sUserName = userName;
		data.m_sUserId   = userName.toLowerCase();
		data.m_sInitials = userName.charAt(0);
		data.m_sTime     = "1700000000000";
		return data;
	}

	function addComments()
	{
		AscTest.ClearDocument();
		logicDocument.PushToContent(AscTest.CreateParagraph());

		let first = createCommentData("Erin", "Please check");
		first.Add_Reply(createCommentData("Frank", "Done"));
		let comment1 = new AscCommon.CComment(logicDocument.Comments, first);
		logicDocument.Comments.Add(comment1);
		let comment2 = new AscCommon.CComment(logicDocument.Comments, createCommentData("Grace", "Typo"));
		logicDocument.Comments.Add(comment2);
		return [comment1.GetId(), comment2.GetId()];
	}

	function getNames(ids)
	{
		let data1 = logicDocument.Comments.Get_ById(ids[0]).GetData();
		let data2 = logicDocument.Comments.Get_ById(ids[1]).GetData();
		return [data1.m_sUserName, data1.m_aReplies[0].m_sUserName, data2.m_sUserName];
	}

	// a stand-in for the editor: the test editor has no interface and no document info
	function createApi(isAuthorOverride)
	{
		let userInfo = new Asc.asc_CUserInfo();
		userInfo.asc_putId("uid-1");
		userInfo.asc_putFullName("Erin Example");
		let docInfo = new Asc.asc_CDocInfo();
		docInfo.asc_putUserInfo(userInfo);

		let api = {
			DocInfo                  : docInfo,
			documentUserId           : "erin",
			changed                  : [],
			private_CanChangeCommentAuthor : AscCommon.baseEditorsApi.prototype.private_CanChangeCommentAuthor,
			private_GetNewCommentAuthor    : AscCommon.baseEditorsApi.prototype.private_GetNewCommentAuthor,
			private_GetLogicDocument : function() { return logicDocument; },
			sync_ChangeCommentData   : function(id) { this.changed.push(id); }
		};
		AscCommon.baseEditorsApi.prototype.asc_setAuthorOverride.call(api, isAuthorOverride);
		return api;
	}

	QUnit.module("Author override");

	QUnit.test("Off by default", function (assert)
	{
		assert.strictEqual(editor.asc_getAuthorOverride(), false, "A new editor keeps the logged-in user as author");

		let api = createApi(undefined);
		assert.strictEqual(api.isAuthorOverride, false, "Only true switches it on");

		let currentName = AscCommon.UserInfoParser.getCurrentName();
		AscCommon.baseEditorsApi.prototype.asc_setLocalUserName.call(api, "Reviewer 1");
		assert.strictEqual(api.DocInfo.asc_getUserName(), "Erin Example", "The user name does not change");
		assert.strictEqual(AscCommon.UserInfoParser.getCurrentName(), currentName, "The current name does not change");

		let ids = addComments();
		Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 1");
		assert.deepEqual(getNames(ids), ["Erin", "Frank", "Grace"], "The comment authors do not change");
		assert.deepEqual(api.changed, [], "The interface gets no change");
	});

	QUnit.test("Your name: new comments and changes get it, the user id stays", function (assert)
	{
		let api = createApi(true);
		let currentName = AscCommon.UserInfoParser.getCurrentName();

		AscCommon.baseEditorsApi.prototype.asc_setLocalUserName.call(api, "Reviewer 1");
		assert.strictEqual(api.DocInfo.asc_getUserName(), "Reviewer 1", "Tracked changes take the name from here");
		assert.strictEqual(api.DocInfo.asc_getUserInfo().asc_getId(), "uid-1", "The user id stays");
		assert.strictEqual(AscCommon.UserInfoParser.getCurrentName(), "Reviewer 1", "New comments take the name from here");

		AscCommon.baseEditorsApi.prototype.asc_setLocalUserName.call(api, "");
		assert.strictEqual(api.DocInfo.asc_getUserName(), "Reviewer 1", "An empty name is ignored");

		AscCommon.UserInfoParser.setCurrentName(currentName);
	});

	QUnit.test("Change comment authors: one comment or all comments and replies, as one undo step", function (assert)
	{
		let api = createApi(true);
		let ids = addComments();

		AscCommon.History.Clear();
		Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 1", [ids[0]]);
		assert.deepEqual(getNames(ids), ["Reviewer 1", "Frank", "Grace"], "Only the chosen comment, not its replies");
		assert.strictEqual(logicDocument.Comments.Get_ById(ids[0]).GetData().m_sUserId, "erin", "The user id stays");
		assert.deepEqual(api.changed, [ids[0]], "The interface gets the changed comment");

		Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 2");
		assert.deepEqual(getNames(ids), ["Reviewer 2", "Reviewer 2", "Reviewer 2"], "All comments and replies");

		Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "");
		assert.deepEqual(getNames(ids), ["Reviewer 2", "Reviewer 2", "Reviewer 2"], "An empty name is ignored");

		logicDocument.Document_Undo();
		assert.deepEqual(getNames(ids), ["Reviewer 1", "Frank", "Grace"], "One undo step for all");
	});

	QUnit.test("Change comment authors: only comments the user may edit", function (assert)
	{
		let api = createApi(true);
		let ids = addComments();

		// permissions.editCommentAuthorOnly: only the user's own comments and replies (the user is "erin")
		assert.strictEqual(Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 1", undefined, true), true, "Something was changed");
		assert.deepEqual(getNames(ids), ["Reviewer 1", "Frank", "Grace"], "Only the own comment, not the replies and comments of others");
		// the comments of the earlier tests are still in the document, the own ones among them change too
		assert.ok(api.changed.indexOf(ids[0]) !== -1 && api.changed.indexOf(ids[1]) === -1, "The interface gets only the changed comments");

		assert.strictEqual(Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 2", [ids[1]], true), false, "A comment of another user is not changed");
		assert.deepEqual(getNames(ids), ["Reviewer 1", "Frank", "Grace"], "Nothing changed");

		// permissions.commentGroups: only comments of the groups the user may edit; the groups stay in the name
		let sep = AscCommon.UserInfoParser.getSeparator();
		let data1 = logicDocument.Comments.Get_ById(ids[0]).GetData().Copy();
		data1.m_sUserName = "Team A" + sep + "Erin";
		data1.m_aReplies[0].m_sUserName = "Team B" + sep + "Frank";
		logicDocument.Comments.Get_ById(ids[0]).SetData(data1);
		AscCommon.UserInfoParser.setParser(true);
		AscCommon.UserInfoParser.setCommentPermissions({"edit": ["Team A"]});
		try
		{
			Asc.asc_docs_api.prototype.asc_ChangeCommentAuthor.call(api, "Reviewer 3");
			assert.deepEqual(getNames(ids), ["Team A" + sep + "Reviewer 3", "Team B" + sep + "Frank", "Grace"], "Only the comments of Team A, with the group kept");
		}
		finally
		{
			AscCommon.UserInfoParser.setCommentPermissions({});
			AscCommon.UserInfoParser.setParser(false);
		}
	});
});
