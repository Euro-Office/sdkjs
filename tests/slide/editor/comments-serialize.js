/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	QUnit.module("Slide comments serialization");

	function MakeComment(authorId, commentId, text, timeZoneBias)
	{
		return {
			WriteAuthorId : authorId,
			WriteTime : "2026-12-01T10:00:00Z",
			WriteCommentId : commentId,
			x : 100,
			y : 200,
			Data : { m_sText : text },
			WriteParentAuthorId : 0,
			WriteParentCommentId : 0,
			AdditionalData : "",
			timeZoneBias : timeZoneBias
		};
	}

	function WriteCommentsStream(comments)
	{
		var writer = new AscCommon.CBinaryFileWriter();
		writer.WriteComments(4, comments);
		return writer.GetData();
	}

	function MakeFirstTimeZoneAttributeUnknown(data, value)
	{
		var start = AscCommon.g_nodeAttributeStart;
		var end = AscCommon.g_nodeAttributeEnd;
		for (var i = 0; i + 6 < data.length; i++)
		{
			if (data[i] === start && data[i + 1] === 9 &&
				data[i + 2] === (value & 0xFF) && data[i + 3] === ((value >> 8) & 0xFF) &&
				data[i + 4] === ((value >> 16) & 0xFF) && data[i + 5] === ((value >> 24) & 0xFF) &&
				data[i + 6] === end)
			{
				data[i + 1] = 42; // an attribute that this reader does not know
				return true;
			}
		}
		return false;
	}

	function ReadComments(data)
	{
		var stream = new AscCommon.FileStream(data, data.length);
		stream.Seek2(1);
		var comments = [];
		var loader = new AscCommon.BinaryPPTYLoader();
		loader.stream = stream;
		loader.ReadComments(comments);
		return comments;
	}

	QUnit.test("Known comment attributes are read back", function (assert)
	{
		var data = WriteCommentsStream([
			MakeComment(1, 101, "First", 60),
			MakeComment(2, 102, "Second", 120)
		]);
		var comments = ReadComments(data);

		assert.strictEqual(comments.length, 2, "both comments are read");
		assert.strictEqual(comments[0].WriteText, "First", "first text");
		assert.strictEqual(comments[0].timeZoneBias, 60, "first time zone bias");
		assert.strictEqual(comments[1].WriteText, "Second", "second text");
		assert.strictEqual(comments[1].timeZoneBias, 120, "second time zone bias");
	});

	QUnit.test("An unknown comment attribute does not drop the comment list", function (assert)
	{
		var data = WriteCommentsStream([
			MakeComment(1, 101, "First", 60),
			MakeComment(2, 102, "Second", 120)
		]);
		assert.ok(MakeFirstTimeZoneAttributeUnknown(data, 60), "the first comment got an unknown attribute");

		var comments = ReadComments(data);

		assert.strictEqual(comments.length, 2, "no comment is dropped");
		assert.strictEqual(comments[0].WriteCommentId, 101, "the comment with the unknown attribute is kept");
		assert.strictEqual(comments[0].WriteText, "First", "its text is kept");
		assert.strictEqual(comments[0].timeZoneBias, null, "the unknown attribute is not misread");
		assert.strictEqual(comments[1].WriteCommentId, 102, "the following comment is kept");
		assert.strictEqual(comments[1].WriteText, "Second", "its text is kept");
		assert.strictEqual(comments[1].timeZoneBias, 120, "its known attribute is still read");
	});
});
