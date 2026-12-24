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
	AscFormat.CHART_STYLE_MANAGER.init();

	logicDocument.addNextSlide(0);
	logicDocument.Set_CurPage(0);
	const apiSlide = builderApi.GetPresentation().GetSlideByIndex(0);

	function AddApiChart(type, seriesCount, styleIndex)
	{
		const values = [[10, 20, 30], [15, 25, 35], [12, 22, 32]].slice(0, seriesCount);
		const names = ["A", "B", "C"].slice(0, seriesCount);
		const apiChart = builderApi.CreateChart(type, values, names, ["x", "y", "z"], 4051300, 2347595, styleIndex);
		apiSlide.AddObject(apiChart);
		return apiChart;
	}

	// The builder has no waterfall charts: move the data of a bar chart into one
	function AddWaterfallChart()
	{
		const chartSpace = AddApiChart("bar", 1).Chart;
		const plotArea = chartSpace.chart.plotArea;
		const barSeries = chartSpace.getAllSeries()[0];

		const values = new AscFormat.CNumericDimension();
		values.setType(AscFormat.NUMERIC_DIMENSION_TYPE_VAL);
		values.addLevelData(barSeries.getNumLit().createDuplicate());
		const data = new AscFormat.CData();
		data.setId(0);
		data.addDimension(values);
		const chartData = new AscFormat.CChartData();
		chartData.addData(data);
		chartSpace.setChartData(chartData);

		const series = new AscFormat.CSeries();
		series.setLayoutId(AscFormat.SERIES_LAYOUT_WATERFALL);
		series.setDataId(0);
		series.setDataLabels(new AscFormat.CDataLabels());
		const region = new AscFormat.CPlotAreaRegion();
		region.addSeries(series);
		plotArea.removeCharts(0, plotArea.charts.length - 1);
		plotArea.setPlotAreaRegion(region);
		chartSpace.recalculate();
		return chartSpace;
	}

	function GetLabels(chartSpace)
	{
		return chartSpace.getAllSeries()[0].getNumPts().map(function (pt) {return pt.compiledDlb;});
	}

	function GetVisibleLabels(chartSpace)
	{
		return GetLabels(chartSpace).map(function (label) {return !!label;});
	}

	function GetFontSize(content)
	{
		content.SetApplyToAll(true);
		const fontSize = content.GetCalculatedTextPr().FontSize;
		content.SetApplyToAll(false);
		return fontSize;
	}

	function GetLabelFontSizes(chartSpace)
	{
		return GetLabels(chartSpace).map(function (label) {return GetFontSize(label.txBody.content);});
	}

	// labelIndex null: all labels of the series
	function ChangeLabels(chartSpace, labelIndex, change)
	{
		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		chartSpace.selection.dataLbls = 0;
		chartSpace.selection.dataLbl = labelIndex;
		change();
		chartSpace.recalculate();
	}

	function Undo(chartSpace)
	{
		logicDocument.Document_Undo();
		chartSpace.recalculate();
	}

	function Redo(chartSpace)
	{
		logicDocument.Document_Redo();
		chartSpace.recalculate();
	}

	function AddTrendline(series, type, forward, backward)
	{
		const trendline = new AscFormat.CTrendLine();
		trendline.setTrendlineType(type);
		trendline.setForward(forward);
		trendline.setBackward(backward);
		series.addTrendline(trendline);
		return trendline;
	}

	QUnit.module("Charts");

	QUnit.test("Trendline settings of all series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const series = chartSpace.getAllSeries();
		function check(expected, message)
		{
			const settings = chartSpace.getAscSettings();
			const actual = [settings.getTrendlineType(), settings.getForecastForward(), settings.getForecastBackward()];
			assert.deepEqual(actual, expected, message);
		}

		check([null, null, null], "No trendline");
		AddTrendline(series[0], AscFormat.st_trendlinetypeLINEAR, 2, 0);
		check([undefined, undefined, undefined], "Only one series has a trendline");
		const trendline = AddTrendline(series[1], AscFormat.st_trendlinetypeLINEAR, 2, 0.5);
		check([AscFormat.st_trendlinetypeLINEAR, 2, undefined], "Only the backward forecast differs");
		trendline.setBackward(0);
		check([AscFormat.st_trendlinetypeLINEAR, 2, 0], "Same trendlines");
	});

	QUnit.test("Error bar type of all series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const series = chartSpace.getAllSeries();
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), null, "No error bars");
		series[1].createAllErrBars(AscFormat.st_errvaltypeCUST);
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), undefined, "Only one series has error bars");
		series[0].createAllErrBars(AscFormat.st_errvaltypeCUST);
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), AscFormat.st_errvaltypeCUST, "Same error bars");
	});

	QUnit.test("Trendline equation state", function (assert)
	{
		const chartSpace = AddApiChart("bar", 3).Chart;
		const series = chartSpace.getAllSeries();
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), null, "No trendline");
		AddTrendline(series[0], AscFormat.st_trendlinetypeLINEAR, 0, 0).setTrendlineLbl(new AscFormat.CDLbl());
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), true, "The last series has no trendline");
		AddTrendline(series[1], AscFormat.st_trendlinetypeLINEAR, 0, 0);
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), undefined, "Mixed");
	});

	QUnit.test("Legend entries answer the text body checks", function (assert)
	{
		const chartSpace = AddApiChart("lineNormal", 2).Chart;
		chartSpace.recalculate();
		const entry = chartSpace.chart.legend.calcEntryes[0];
		assert.strictEqual(entry.isControl(), false, "A legend entry is no control");
		assert.strictEqual(entry.getHorizontalRule(), null, "A legend entry is no horizontal line");
	});

	QUnit.test("Change the type of the only series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 1).Chart;
		const plotArea = chartSpace.chart.plotArea;
		plotArea.charts[0].tryCreateNewChartFormSeries(chartSpace.getAllSeries()[0], Asc.c_oAscChartTypeSettings.pie, false);
		assert.strictEqual(plotArea.charts.length, 1, "The empty bar chart is removed");
		assert.strictEqual(plotArea.charts[0].getObjectType(), AscDFH.historyitem_type_PieChart, "The series is in a pie chart");
		assert.strictEqual(chartSpace.getAllSeries().length, 1, "The series is kept");
	});

	QUnit.test("Format data labels of a waterfall chart", function (assert)
	{
		const chartSpace = AddWaterfallChart();
		const initialSize = GetLabelFontSizes(chartSpace)[0];

		ChangeLabels(chartSpace, 1, function ()
		{
			chartSpace.paragraphAdd(new AscCommonWord.ParaTextPr({FontSize : 22}));
		});
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, 22, initialSize], "Font size of one label");
		Undo(chartSpace);
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, initialSize, initialSize], "Undo");
		Redo(chartSpace);
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, 22, initialSize], "Redo");

		ChangeLabels(chartSpace, null, function ()
		{
			chartSpace.paragraphAdd(new AscCommonWord.ParaTextPr({FontSize : 30}));
			const fill = new Asc.asc_CShapeFill();
			fill.type = Asc.c_oAscFill.FILL_TYPE_SOLID;
			fill.fill = new Asc.asc_CFillSolid();
			fill.fill.color = AscCommon.CreateAscColorCustom(255, 0, 0);
			chartSpace.changeFill(fill);
		});
		assert.deepEqual(GetLabelFontSizes(chartSpace), [30, 30, 30], "Font size of all labels");
		GetLabels(chartSpace).forEach(function (label)
		{
			assert.ok(label.brush.isSolidFillRGB(), "Fill of all labels");
		});
	});

	QUnit.test("Remove data labels of a waterfall chart", function (assert)
	{
		const chartSpace = AddWaterfallChart();
		const remove = chartSpace.remove.bind(chartSpace);

		ChangeLabels(chartSpace, 1, remove);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "One label is removed");
		Undo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, true, true], "Undo one label");
		Redo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "Redo one label");

		ChangeLabels(chartSpace, null, remove);
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, false], "All labels are removed");
		Undo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "Undo all labels");
	});

	QUnit.test("Label visibility of a waterfall chart", function (assert)
	{
		function hideAll(target)
		{
			target.setVisibility(new AscFormat.CDataLabelVisibilities());
			target.visibility.setSeriesName(false);
			target.visibility.setCategoryName(false);
			target.visibility.setValue(false);
		}

		const chartSpace = AddWaterfallChart();
		const dataLabels = chartSpace.getAllSeries()[0].dataLabels;
		const label = new AscFormat.CDataLabel();
		label.setIdx(2);
		dataLabels.addDataLabel(label);
		hideAll(label);
		chartSpace.handleUpdateDataLabels();
		chartSpace.recalculate();
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, true, false], "A label with its own visibility");

		hideAll(dataLabels);
		label.visibility.setValue(true);
		chartSpace.handleUpdateDataLabels();
		chartSpace.recalculate();
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, true], "Only one label is shown");

		ChangeLabels(chartSpace, null, chartSpace.remove.bind(chartSpace));
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, false], "Removing all labels includes that one");
	});

	QUnit.test("Chart style index", function (assert)
	{
		[[1, 1], [48, 48], [0, 2], [49, 2], [201, 2], [-1, 2], [2.5, 2], [NaN, 2], [Infinity, 2], [null, 2], [undefined, 2], ["5", 2]].forEach(function (pair)
		{
			const chartSpace = AddApiChart("bar", 1, pair[0]).Chart;
			assert.strictEqual(chartSpace.style, pair[1], "Style " + pair[0]);
			chartSpace.recalculate();
			assert.ok(chartSpace.chartObj, "Chart with style " + pair[0] + " is calculated");
		});
	});

	QUnit.test("New chart titles get the chart style and keep the given font", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const plotArea = apiChart.Chart.chart.plotArea;
		apiChart.SetTitle("Title", 21, true);
		apiChart.SetHorAxisTitle("Horizontal", 11, true);
		apiChart.SetVerAxisTitle("Vertical", 12, true);
		[
			[apiChart.Chart.chart.title, 21],
			[plotArea.getHorizontalAxis().title, 11],
			[plotArea.getVerticalAxis().title, 12]
		].forEach(function (pair)
		{
			const text = pair[0].tx.rich.content;
			assert.ok(pair[0].spPr, "Title has the shape style of the chart");
			assert.strictEqual(GetFontSize(text), pair[1], "Font size");
			assert.strictEqual(text.Content[0].Content[0].Pr.Bold, true, "Bold");
		});

		apiChart.SetTitle("");
		assert.strictEqual(apiChart.Chart.chart.title, null, "An empty text removes the title");
	});

	QUnit.test("New data labels get the chart style", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const chart = apiChart.Chart.chart.plotArea.charts[0];
		const series = chart.series[0];
		chart.setDLbls(null);
		series.setDLbls(null);
		apiChart.SetShowPointDataLabel(0, 0, false, false, true, false);
		assert.ok(series.dLbls.txPr, "Labels of the series have a text style");
		assert.deepEqual([series.dLbls.showVal, series.dLbls.findDLblByIdx(0).showVal], [false, true], "Only the given label is shown");
		apiChart.SetShowDataLabels(false, false, true, false);
		assert.ok(chart.dLbls.txPr, "Labels of the chart have a text style");
	});

	QUnit.test("Legend position", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const chart = apiChart.Chart.chart;
		const positions = Asc.c_oAscChartLegendShowSettings;

		["left", "top", "right", "bottom"].forEach(function (position)
		{
			assert.strictEqual(apiChart.SetLegendPos(position), true, "Move the legend to " + position);
			assert.strictEqual(chart.legend.legendPos, positions[position], "The legend is at " + position);
		});
		const oldLegend = chart.legend;
		["center", "", null, undefined].forEach(function (position)
		{
			assert.strictEqual(apiChart.SetLegendPos(position), false, "Unknown position " + position);
		});
		assert.strictEqual(chart.legend, oldLegend, "Unknown positions keep the legend");
		assert.strictEqual(chart.legend.legendPos, positions.bottom, "Unknown positions don't move the legend");

		assert.strictEqual(apiChart.SetLegendPos("none"), true, "Remove the legend");
		assert.strictEqual(chart.legend, null, "The legend is removed");
		assert.strictEqual(apiChart.SetLegendPos("center"), false, "Unknown position without a legend");
		assert.strictEqual(chart.legend, null, "No legend is added");

		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		assert.strictEqual(apiChart.SetLegendPos("left"), true, "Add a legend");
		const newLegend = chart.legend;
		function checkNewLegend(message)
		{
			assert.strictEqual(chart.legend, newLegend, message);
			assert.deepEqual([newLegend.legendPos, newLegend.overlay], [positions.left, false], message + ": position");
			assert.ok(newLegend.txPr && newLegend.spPr, message + ": chart style");
		}
		checkNewLegend("New legend");
		Undo(apiChart.Chart);
		assert.strictEqual(chart.legend, null, "Undo removes the legend");
		Redo(apiChart.Chart);
		checkNewLegend("Redo");
	});
});
