/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const builderApi = AscBuilder.Slide.Api;
	if (AscBuilder.Slide.init)
		AscBuilder.Slide.init();

	const NO_ATTRIBUTES = [0xFA, 0xFB];
	const RED = [200, 10, 20];

	// Same layout as StartRecord/EndRecord in core: id, size of the content, content
	function Long(value)
	{
		return [value & 0xFF, (value >> 8) & 0xFF, (value >> 16) & 0xFF, (value >> 24) & 0xFF];
	}
	function Rec(id, ...parts)
	{
		const content = parts.flat();
		return [id].concat(Long(content.length), content);
	}
	function RgbRec(rgb)
	{
		return Rec(1, [0xFA, 0, rgb[0], 1, rgb[1], 2, rgb[2], 0xFB]);
	}
	const SOLID_RED = Rec(3, Rec(0, RgbRec(RED)));
	const CONTAINER_ATTRIBUTES = [0xFA, 0, ...Long(2), 0x61, 0, 0x62, 0, 1, 1, 0xFB];
	const ALPHA_FLOOR = Rec(1, Rec(12));
	const ALPHA_MOD_FIX = Rec(1, Rec(21, [0xFA, 0, ...Long(50000), 0xFB]));

	function ContainerForCore(...effects)
	{
		return Rec(24, CONTAINER_ATTRIBUTES, [0], Long(effects.length), ...effects);
	}
	function ContainerFromCore(...effects)
	{
		return Rec(24, CONTAINER_ATTRIBUTES, Rec(0, [0], Long(effects.length), ...effects));
	}

	function CreateContainer(...effects)
	{
		const container = new AscFormat.CEffectContainer();
		container.name = "ab";
		container.type = 1;
		container.effectList = effects;
		return container;
	}
	function CreateAlphaModFix()
	{
		const effect = new AscFormat.CAlphaModFix();
		effect.amt = 50000;
		return effect;
	}
	function Create(className, property, value)
	{
		const effect = new AscFormat[className]();
		effect[property] = value;
		return effect;
	}
	function CreateEffects()
	{
		const color = AscFormat.CreateUniColorRGB(...RED);
		const blend = Create("CBlend", "cont", CreateContainer(new AscFormat.CAlphaFloor(), CreateAlphaModFix()));
		blend.blend = 2;
		return {
			fill : Create("CFillEffect", "fill", AscFormat.CreateSolidFillRGB(...RED)),
			clrRepl : Create("CClrRepl", "color", color),
			alphaInv : Create("CAlphaInv", "color", color),
			alphaMod : Create("CAlphaMod", "cont", CreateContainer(new AscFormat.CAlphaFloor(), CreateAlphaModFix())),
			blend : blend
		};
	}

	const BLEND_ATTRIBUTES = [0xFA, 0, 2, 0xFB];
	const EXPECTED_BYTES = {
		fill : Rec(25, NO_ATTRIBUTES, Rec(0, SOLID_RED)),
		clrRepl : Rec(26, NO_ATTRIBUTES, Rec(0, RgbRec(RED))),
		alphaInv : Rec(28, NO_ATTRIBUTES, Rec(0, RgbRec(RED))),
		alphaMod : Rec(29, NO_ATTRIBUTES, Rec(0, ContainerForCore(ALPHA_FLOOR, ALPHA_MOD_FIX))),
		blend : Rec(30, BLEND_ATTRIBUTES, Rec(0, ContainerForCore(ALPHA_FLOOR, ALPHA_MOD_FIX)))
	};

	function Write(effect)
	{
		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteEffect(effect);
		return Array.from(writer.data.slice(0, writer.pos));
	}

	// Another record follows, like in a file: the reader has to stop at the end of the effect
	function Read(assert, bytes)
	{
		const data = new Uint8Array(Rec(0, bytes).slice(1).concat(Rec(7, [1, 2, 3, 0xFB])));
		const loader = new AscCommon.BinaryPPTYLoader();
		loader.stream = new AscCommon.FileStream(data, data.length);
		const effect = loader.ReadEffect();
		assert.strictEqual(loader.stream.cur, bytes.length + 4, "The reader stops at the end of the effect");
		return effect;
	}

	function GetRgb(uniColor)
	{
		const rgba = uniColor && uniColor.color && uniColor.color.RGBA;
		return rgba ? [rgba.R, rgba.G, rgba.B] : null;
	}
	function GetContainerValues(container)
	{
		return {
			name : container.name,
			type : container.type,
			effects : container.effectList.map(effect => [effect.Type, effect.amt])
		};
	}
	const GET_VALUES = {
		fill : effect => GetRgb(effect.fill.fill && effect.fill.fill.color),
		clrRepl : effect => GetRgb(effect.color),
		alphaInv : effect => GetRgb(effect.color),
		alphaMod : effect => GetContainerValues(effect.cont),
		blend : effect => [effect.blend, GetContainerValues(effect.cont)]
	};
	const CONTAINER_VALUES = {name : "ab", type : 1, effects : [[12, undefined], [21, 50000]]};
	const EXPECTED_VALUES = {
		fill : RED,
		clrRepl : RED,
		alphaInv : RED,
		alphaMod : CONTAINER_VALUES,
		blend : [2, CONTAINER_VALUES]
	};
	const EFFECT_NAMES = Object.keys(EXPECTED_BYTES);

	function CheckRead(assert, name, bytes)
	{
		const effect = Read(assert, bytes);
		assert.strictEqual(effect.Type, bytes[0], name + ": type");
		assert.deepEqual(GET_VALUES[name](effect), EXPECTED_VALUES[name], name + ": values");
		assert.deepEqual(Write(effect), EXPECTED_BYTES[name], name + ": saved again in the layout core reads");
	}

	QUnit.module("Picture effects");

	QUnit.test("Effects are written in the layout core reads", function (assert)
	{
		const effects = CreateEffects();
		EFFECT_NAMES.forEach(name => assert.deepEqual(Write(effects[name]), EXPECTED_BYTES[name], name));
	});

	QUnit.test("Written effects are read back with all values", function (assert)
	{
		const effects = CreateEffects();
		EFFECT_NAMES.forEach(name => CheckRead(assert, name, Write(effects[name])));
	});

	QUnit.test("Effects from core with attribute markers", function (assert)
	{
		["fill", "clrRepl", "alphaInv"].forEach(name => CheckRead(assert, name, EXPECTED_BYTES[name]));
		CheckRead(assert, "alphaMod", Rec(29, NO_ATTRIBUTES, Rec(0, ContainerFromCore(ALPHA_FLOOR, ALPHA_MOD_FIX))));
		CheckRead(assert, "blend", Rec(30, BLEND_ATTRIBUTES, Rec(0, ContainerFromCore(ALPHA_FLOOR, ALPHA_MOD_FIX))));
	});

	QUnit.test("Effects from older core versions without attribute markers", function (assert)
	{
		CheckRead(assert, "fill", Rec(25, Rec(0, SOLID_RED)));
		CheckRead(assert, "clrRepl", Rec(26, Rec(0, RgbRec(RED))));
		CheckRead(assert, "alphaInv", Rec(28, Rec(0, RgbRec(RED))));
		CheckRead(assert, "alphaMod", Rec(29, Rec(0, ContainerFromCore(ALPHA_FLOOR, ALPHA_MOD_FIX))));
	});

	QUnit.test("Effect containers: empty and nested", function (assert)
	{
		const empty = Create("CAlphaMod", "cont", CreateContainer());
		assert.deepEqual(Read(assert, Write(empty)).cont.effectList, [], "Written by the editor");
		assert.deepEqual(Read(assert, Rec(29, NO_ATTRIBUTES, Rec(0, ContainerFromCore()))).cont.effectList, [], "Written by core");

		const inner = CreateContainer(new AscFormat.CAlphaFloor(), CreateAlphaModFix());
		const nested = Read(assert, Write(Create("CAlphaMod", "cont", CreateContainer(inner))));
		assert.strictEqual(nested.cont.effectList.length, 1, "The nested container is kept");
		assert.deepEqual(GetContainerValues(nested.cont.effectList[0]), CONTAINER_VALUES, "With its values");
	});

	QUnit.test("A too large effect count does not read past the container", function (assert)
	{
		const container = Rec(24, CONTAINER_ATTRIBUTES, [0], Long(1000), ALPHA_FLOOR, ALPHA_MOD_FIX);
		const effect = Read(assert, Rec(29, NO_ATTRIBUTES, Rec(0, container)));
		assert.deepEqual(GetContainerValues(effect.cont), CONTAINER_VALUES);
	});

	function CreateBlipFill(effects)
	{
		const uniFill = new AscFormat.CUniFill();
		uniFill.fill = new AscFormat.CBlipFill();
		uniFill.fill.RasterImageId = "image1.png";
		uniFill.fill.Effects = effects;
		return uniFill;
	}
	function CheckFill(assert, uniFill, message)
	{
		assert.deepEqual(uniFill.fill.Effects.map(Write), EFFECT_NAMES.map(name => EXPECTED_BYTES[name]), message);
	}

	QUnit.test("Copies and changes sent to co-editors keep the effects", function (assert)
	{
		const uniFill = CreateBlipFill(Object.values(CreateEffects()));
		CheckFill(assert, uniFill.createDuplicate(), "Copy");

		const writer = AscCommon.History.BinaryWriter;
		const start = writer.GetCurPosition();
		uniFill.Write_ToBinary(writer);
		writer.WriteLong(12345);
		const reader = new AscCommon.FT_Stream2(writer.data.slice(start, writer.GetCurPosition()), writer.GetCurPosition() - start);
		const received = new AscFormat.CUniFill();
		received.Read_FromBinary(reader);
		CheckFill(assert, received, "Change of a co-editor");
		assert.strictEqual(reader.GetLong(), 12345, "The next change is read from the right position");
	});

	QUnit.test("Undo and redo keep the effects", function (assert)
	{
		logicDocument.addNextSlide(0);
		const shape = builderApi.CreateShape("rect", 36000, 36000).Shape;
		builderApi.GetPresentation().GetSlideByIndex(0).AddObject(new AscBuilder.ApiShape(shape));

		function SetFill(uniFill)
		{
			logicDocument.StartAction(0);
			shape.spPr.setFill(uniFill);
			logicDocument.FinalizeAction();
		}
		SetFill(CreateBlipFill(Object.values(CreateEffects())));
		SetFill(AscFormat.CreateSolidFillRGB(...RED));

		logicDocument.Document_Undo();
		CheckFill(assert, shape.spPr.Fill, "Undo");
		logicDocument.Document_Redo();
		assert.strictEqual(shape.spPr.Fill.fill.type, Asc.c_oAscFill.FILL_TYPE_SOLID, "Redo");
		logicDocument.Document_Undo();
		CheckFill(assert, shape.spPr.Fill, "Undo again");
	});

	QUnit.test("JSON keeps the colour of the alphaInv effect", function (assert)
	{
		const effect = CreateEffects().alphaInv;
		const json = new AscJsonConverter.WriterToJSON().SerEffect(effect);
		const result = new AscJsonConverter.ReaderFromJSON().EffectFromJSON(json);
		assert.deepEqual(GetRgb(result.color), RED);

		const withoutColor = new AscJsonConverter.WriterToJSON().SerEffect(new AscFormat.CAlphaInv());
		assert.strictEqual(new AscJsonConverter.ReaderFromJSON().EffectFromJSON(withoutColor).color, null, "The colour is optional");
	});

	QUnit.test("Changes sent to co-editors keep the effect container of a shape", function (assert)
	{
		[[null, null], [0, null], [1, "x"]].forEach(([type, name]) =>
		{
			const effectProps = new AscFormat.CEffectProperties();
			effectProps.EffectDag = CreateContainer(new AscFormat.CAlphaFloor(), CreateAlphaModFix());
			effectProps.EffectDag.type = type;
			effectProps.EffectDag.name = name;
			effectProps.EffectLst = new AscFormat.CEffectLst();

			const writer = AscCommon.History.BinaryWriter;
			const start = writer.GetCurPosition();
			effectProps.Write_ToBinary(writer);
			writer.WriteLong(12345);
			const size = writer.GetCurPosition() - start;
			const reader = new AscCommon.FT_Stream2(writer.data.slice(start, start + size), size);
			const received = new AscFormat.CEffectProperties();
			received.Read_FromBinary(reader);

			const message = "type " + type + ", name " + name;
			assert.deepEqual(GetContainerValues(received.EffectDag), GetContainerValues(effectProps.EffectDag), message);
			assert.ok(received.EffectLst, message + ": effect list");
			assert.strictEqual(reader.GetLong(), 12345, message + ": the next change is read from the right position");
		});
	});

	QUnit.test("JSON keeps effect containers", function (assert)
	{
		const writer = new AscJsonConverter.WriterToJSON();
		const reader = new AscJsonConverter.ReaderFromJSON();
		const effects = CreateEffects();
		["alphaMod", "blend"].forEach(name =>
		{
			const result = reader.EffectFromJSON(writer.SerEffect(effects[name]));
			assert.deepEqual(GET_VALUES[name](result), EXPECTED_VALUES[name], name);
		});

		const container = effects.alphaMod.cont;
		const nested = reader.EffectFromJSON(writer.SerEffect(Create("CAlphaMod", "cont", CreateContainer(container))));
		assert.deepEqual(GetContainerValues(nested.cont.effectList[0]), CONTAINER_VALUES, "Nested container");

		const effectProps = reader.EffectPropsFromJSON(writer.SerEffectDag(container));
		assert.deepEqual(GetContainerValues(effectProps.EffectDag), CONTAINER_VALUES, "Effect container of a shape");

		const unknown = reader.EffectContainerFromJSON({"effectList" : [{"type" : "unknown"}]});
		assert.deepEqual(unknown.effectList, [], "An unknown effect is skipped");
	});
});
