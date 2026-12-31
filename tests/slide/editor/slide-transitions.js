/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const Types = Asc.c_oAscSlideTransitionTypes;
	const Params = Asc.c_oAscSlideTransitionParams;

	function Parse(tag, attrs)
	{
		const transition = new Asc.CAscSlideTransition();
		const names = Object.keys(attrs || {});
		const matched = transition.parseXmlParameters(tag, names, names.map(function (name) { return attrs[name]; }));
		return {matched : matched, type : transition.TransitionType, option : transition.TransitionOption, transition : transition};
	}

	function Write(transition)
	{
		const names = [], values = [];
		const tag = transition.fillXmlParams(names, values);
		const attrs = {};
		names.forEach(function (name, i) { attrs[name] = values[i]; });
		return {tag : tag, attrs : attrs};
	}

	QUnit.module("Slide transitions");

	QUnit.test("Transition duration respects the editor limit", function (assert)
	{
		const transition = new Asc.CAscSlideTransition();
		transition.put_TransitionDuration(0);
		assert.strictEqual(transition.get_TransitionDuration(), 0);
		transition.put_TransitionDuration(120000);
		assert.strictEqual(transition.get_TransitionDuration(), 120000);
		transition.applyProps({TransitionDuration: 300001});
		assert.strictEqual(transition.get_TransitionDuration(), 300000);
		transition.put_TransitionDuration(300001);
		assert.strictEqual(transition.get_TransitionDuration(), 300000);
	});

	QUnit.test("Reading an oversized transition caps its duration", function (assert)
	{
		const transition = new Asc.CAscSlideTransition();
		const data = new Uint8Array([0, 0, 1, 255, 255, 255, 127, 0, 0, 0, 0]);
		transition.Read_FromBinary(new AscCommon.FileStream(data, data.length));
		assert.strictEqual(transition.get_TransitionDuration(), 300000);
	});

	QUnit.test("Imported transitions respect the duration limit", function (assert)
	{
		const loader = new AscCommon.BinaryPPTYLoader();
		const data = new Uint8Array([7, 0, 0, 0, AscCommon.g_nodeAttributeStart, 2, 255, 255, 255, 127, AscCommon.g_nodeAttributeEnd]);
		loader.stream = new AscCommon.FileStream(data, data.length);
		assert.strictEqual(loader.ReadTransition().get_TransitionDuration(), 300000);

		const reader = Object.create(AscJsonConverter.ReaderFromJSON.prototype);
		assert.strictEqual(reader.TransitionFromJSON({type: "fade", transDur: 300001}).get_TransitionDuration(), 300000);
	});

	QUnit.test("New WebGL transition types are read from the XML", function (assert)
	{
		let result = Parse("p14:vortex", {dir : "r"});
		assert.ok(result.matched && result.type === Types.Vortex && result.option === Params.Vortex_Left, "Vortex to the right moves left");
		result = Parse("p14:honeycomb");
		assert.ok(result.matched && result.type === Types.Honeycomb, "Honeycomb");
		result = Parse("p14:ferris", {dir : "r"});
		assert.ok(result.matched && result.option === Params.Ferris_Right, "Ferris from the right");
		result = Parse("p14:prism", {dir : "u", isInverted : "1"});
		assert.ok(result.matched && result.option === Params.Prism_Down_Inverted, "Inverted prism from below");
	});

	QUnit.test("Transitions are written back with the same direction", function (assert)
	{
		[
			["p14:vortex", {dir : "u"}],
			["p14:ripple", {dir : "lu"}],
			["p14:ferris", {dir : "r"}],
			["p14:switch", {dir : "r"}],
			["p:split", {orient : "vert", dir : "in"}]
		].forEach(function (item)
		{
			const written = Write(Parse(item[0], item[1]).transition);
			assert.strictEqual(written.tag, item[0], item[0] + " tag");
			Object.keys(item[1]).forEach(function (name)
			{
				assert.strictEqual(written.attrs[name], item[1][name], item[0] + " " + name);
			});
		});
	});

	QUnit.test("Random only picks transitions that can be played", function (assert)
	{
		const unplayable = [Types.Pan, Types.Glitter, Types.Flash, Types.Shred, Types.Reveal];
		const transition = new Asc.CAscSlideTransition();
		transition.TransitionType = Types.Random;
		const picked = [];
		for (let i = 0; i < 500; ++i)
		{
			const type = transition.getTypeAndOption().Type;
			if (unplayable.indexOf(type) !== -1 && picked.indexOf(type) === -1)
				picked.push(type);
		}
		assert.deepEqual(picked, [], "No removed transition is picked");
	});

	QUnit.test("Split without an orientation is horizontal", function (assert)
	{
		const result = Parse("p:split");
		assert.strictEqual(result.option, Params.Split_HorizontalOut, "Horizontal out by default");
	});
});
