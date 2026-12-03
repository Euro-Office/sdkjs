// SPDX-FileCopyrightText: 2026 Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	function lin(v)
	{
		v /= 255;
		return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
	}
	function luminance(c)
	{
		return 0.2126 * lin(c.R) + 0.7152 * lin(c.G) + 0.0722 * lin(c.B);
	}
	function contrast(a, b)
	{
		const la = luminance(a), lb = luminance(b);
		return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
	}
	function hex(s)
	{
		return {R : parseInt(s.substr(1, 2), 16), G : parseInt(s.substr(3, 2), 16), B : parseInt(s.substr(5, 2), 16)};
	}

	// Backgrounds of the dark interface themes, and text colours seen in templates
	const backgrounds = ['#555555', '#222222', '#121212'];
	const colours = ['#000000', '#090909', '#0A0A0A', '#333333', '#1F2A44', '#C82828', '#0000B4',
		'#2E74B5', '#70AD47', '#808080', '#C8C8C8', '#FFFFFF'];

	QUnit.module('Dark mode colours');

	QUnit.test('darkModeCorrectColorContrast reaches WCAG AA contrast', function (assert) {
		backgrounds.forEach(function (bgHex) {
			const bg = hex(bgHex);
			colours.forEach(function (colourHex) {
				const c = hex(colourHex);
				const result = AscCommon.darkModeCorrectColorContrast(c.R, c.G, c.B, bg);
				assert.ok(contrast(result, bg) >= 4.5, colourHex + ' on ' + bgHex + ': ' + contrast(result, bg).toFixed(2) + ':1');
			});
		});
	});

	QUnit.test('darkModeCorrectColorContrast keeps colours that already contrast enough', function (assert) {
		const bg = hex('#222222');
		['#FFFFFF', '#C8C8C8', '#70AD47'].forEach(function (colourHex) {
			const c = hex(colourHex);
			const result = AscCommon.darkModeCorrectColorContrast(c.R, c.G, c.B, bg);
			assert.deepEqual(result, c, colourHex + ' is kept');
		});
	});

	QUnit.test('darkModeCorrectColorContrast does not lower the contrast of black text', function (assert) {
		backgrounds.forEach(function (bgHex) {
			const bg = hex(bgHex);
			const result = AscCommon.darkModeCorrectColorContrast(0, 0, 0, bg);
			const inverted = {R : 255, G : 255, B : 255};
			assert.ok(contrast(result, bg) >= contrast(inverted, bg) - 0.05, 'black on ' + bgHex);
		});
	});

	function recordingGraphics()
	{
		const g = new AscCommon.CGraphicsBase();
		g.recorded = [];
		g.p_color = function (r, gr, b, a) { this.recorded.push({R : r, G : gr, B : b}); };
		g.b_color1 = function (r, gr, b, a) { this.recorded.push({R : r, G : gr, B : b}); };
		g.b_color2 = function (r, gr, b, a) { this.recorded.push({R : r, G : gr, B : b}); };
		return g;
	}

	QUnit.test('setDarkMode(4) corrects colours inside shapes', function (assert) {
		const bg = hex('#222222');
		const g = recordingGraphics();
		g.setDarkMode(4, bg);
		g.StartDrawShape();
		g.b_color1(51, 51, 51, 255);
		g.EndDrawShape();
		const drawn = g.recorded[0];
		assert.ok(contrast(drawn, bg) >= 4.5, '#333333 inside a shape is drawn with ' + contrast(drawn, bg).toFixed(2) + ':1');
	});

	QUnit.test('setDarkMode(2) and setDarkMode(3) do not throw', function (assert) {
		[2, 3].forEach(function (mode) {
			const g = recordingGraphics();
			let error = null;
			try
			{
				g.setDarkMode(mode);
			}
			catch (e)
			{
				error = e;
			}
			assert.strictEqual(error, null, 'mode ' + mode);
		});
	});
});
