/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	let logicDocument = AscTest.CreateLogicDocument();

	function CreateTextBox()
	{
		let shapeTrack = new AscFormat.NewShapeTrack("rect", 0, 0, logicDocument.theme, null, null, null, 0);
		shapeTrack.track({}, 50, 30);
		let shape = shapeTrack.getShape(true, logicDocument.GetDrawingDocument(), null);
		shape.setBDeleted(false);
		shape.createTextBoxContent();
		return shape;
	}

	function CreateGroup(drawings)
	{
		let group = new AscFormat.CGroupShape();
		group.setSpPr(new AscFormat.CSpPr());
		group.spPr.setParent(group);
		group.spPr.setXfrm(new AscFormat.CXfrm());
		group.spPr.xfrm.setParent(group.spPr);
		for (let i = 0; i < drawings.length; ++i)
		{
			drawings[i].setGroup(group);
			group.addToSpTree(group.spTree.length, drawings[i]);
		}
		group.setBDeleted(false);
		return group;
	}

	function AddDrawingToDocument(graphicObject)
	{
		let drawing = new ParaDrawing(100, 100, null, logicDocument.GetDrawingDocument(), logicDocument, null);
		graphicObject.setParent(drawing);
		drawing.Set_GraphicObject(graphicObject);

		let p   = AscTest.CreateParagraph();
		let run = new AscWord.CRun();
		p.AddToContent(0, run);
		run.AddToContent(0, drawing);
		logicDocument.AddToContent(logicDocument.GetElementsCount(), p);
		return p;
	}

	function GetFirstParagraph(shape)
	{
		return shape.getDocContent().GetElement(0);
	}

	QUnit.module("Paragraphs in grouped shapes");

	QUnit.test("CDocument.GetAllParagraphs collects paragraphs from grouped shapes", function(assert)
	{
		AscTest.ClearDocument();

		// A group with two text boxes and a nested group, which also has two text boxes
		let outerShape  = CreateTextBox();
		let outerShape2 = CreateTextBox();
		let innerShape  = CreateTextBox();
		let innerShape2 = CreateTextBox();

		let innerGroup = CreateGroup([innerShape, innerShape2]);
		let outerGroup = CreateGroup([outerShape, outerShape2, innerGroup]);
		let drawingParagraph = AddDrawingToDocument(outerGroup);

		let shapeParagraphs = [
			GetFirstParagraph(outerShape),
			GetFirstParagraph(outerShape2),
			GetFirstParagraph(innerShape),
			GetFirstParagraph(innerShape2)
		];

		let paragraphs = logicDocument.GetAllParagraphs({All : true});
		assert.ok(-1 !== paragraphs.indexOf(drawingParagraph), "The paragraph holding the group is returned");
		assert.ok(-1 !== paragraphs.indexOf(shapeParagraphs[0]), "The paragraph of a grouped text box is returned");
		assert.ok(-1 !== paragraphs.indexOf(shapeParagraphs[2]), "The paragraph of a text box in a nested group is returned");
		assert.strictEqual(new Set(paragraphs).size, paragraphs.length, "No paragraph is returned twice");

		let groupParagraphs = outerGroup.GetAllParagraphs({All : true});
		assert.deepEqual(groupParagraphs, shapeParagraphs, "The group returns the paragraphs of its shapes and of its nested group, in order");

		let passedArray = [];
		assert.strictEqual(outerGroup.GetAllParagraphs({All : true}, passedArray), passedArray, "The group fills and returns the array it is given");
		assert.strictEqual(passedArray.length, 4, "The given array gets every paragraph of the group");
	});
});
