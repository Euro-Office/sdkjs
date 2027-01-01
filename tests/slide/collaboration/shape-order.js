/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const history       = AscCommon.History;

	function createShape(name)
	{
		let shape = new AscFormat.CShape();
		shape.testName = name;
		return shape;
	}
	function getOrder(owner)
	{
		return owner.cSld.spTree.map(function(shape) { return shape.testName; }).join("");
	}
	/**
	 * Fill the slide or notes page with the shapes A, B, C and D, and share it with the other users
	 */
	function fill(owner)
	{
		history.Create_NewPoint();
		while (owner.cSld.spTree.length)
			owner.removeFromSpTreeByPos(0);
		["A", "B", "C", "D"].forEach(function(name, index) {
			owner.addToSpTreeToPos(index, createShape(name));
		});
		history.Clear();
		owner.Clear_ContentChanges();
		return owner;
	}
	function remove(owner, names)
	{
		history.Create_NewPoint();
		names.split("").forEach(function(name) {
			owner.removeFromSpTreeByPos(getOrder(owner).indexOf(name));
		});
	}
	/**
	 * Another user, who still sees ABCD, has put shape X at the position
	 */
	function loadInsertion(owner, type, pos)
	{
		let change = new AscDFH.CChangesDrawingsContentPresentation(owner, type, pos, [createShape("X")], true);
		change.UseArray = true;
		change.PosArray = [pos];
		change.Load();
	}

	const owners = {
		"slide" : {
			type : AscDFH.historyitem_SlideAddToSpTree,
			get  : function() { return logicDocument.Slides[0]; }
		},
		"notes page" : {
			type : AscDFH.historyitem_NotesAddToSpTree,
			get  : function() { return logicDocument.Slides[0].notes; }
		}
	};

	QUnit.module("Shape order in co-editing", {
		before : function()
		{
			if (!logicDocument.GetSlidesCount())
				logicDocument.addNextSlide(0);
		}
	});

	Object.keys(owners).forEach(function(name)
	{
		const get  = owners[name].get;
		const type = owners[name].type;

		QUnit.test("A shape from another user after shapes were removed, " + name, function(assert)
		{
			let owner = fill(get());
			remove(owner, "B");
			assert.strictEqual(getOrder(owner), "ACD", "B is removed");
			loadInsertion(owner, type, 2);
			assert.strictEqual(getOrder(owner), "AXCD", "Removed: X is behind C");

			owner = fill(get());
			remove(owner, "B");
			history.Undo();
			assert.strictEqual(getOrder(owner), "ABCD", "The removal is undone");
			loadInsertion(owner, type, 2);
			assert.strictEqual(getOrder(owner), "ABXCD", "Undone: X is between B and C");

			owner = fill(get());
			remove(owner, "B");
			history.Undo();
			history.Redo();
			assert.strictEqual(getOrder(owner), "ACD", "The removal is redone");
			loadInsertion(owner, type, 2);
			assert.strictEqual(getOrder(owner), "AXCD", "Redone: X is behind C");

			owner = fill(get());
			remove(owner, "AC");
			history.Undo();
			history.Redo();
			assert.strictEqual(getOrder(owner), "BD", "Two removals are redone");
			loadInsertion(owner, type, 3);
			assert.strictEqual(getOrder(owner), "BXD", "Two redone: X is between B and D");
		});
	});
});
