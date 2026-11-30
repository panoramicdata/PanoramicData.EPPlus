/*******************************************************************************
 * You may amend and distribute as you like, but don't remove this header!
 *
 * EPPlus provides server-side generation of Excel 2007/2010 spreadsheets.
 * See https://github.com/JanKallman/EPPlus for details.
 *
 * Copyright (C) 2011  Jan Källman
 *
 * This library is free software; you can redistribute it and/or
 * modify it under the terms of the GNU Lesser General Public
 * License as published by the Free Software Foundation; either
 * version 2.1 of the License, or (at your option) any later version.

 * This library is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  
 * See the GNU Lesser General Public License for more details.
 *
 * The GNU Lesser General Public License can be viewed at http://www.opensource.org/licenses/lgpl-license.php
 * If you unfamiliar with this license or have questions about it, here is an http://www.gnu.org/licenses/gpl-faq.html
 *
 * All code and executables are provided "as is" with no warranty either express or implied. 
 * The author accepts no liability for any damage or loss of business that this product may cause.
 *
 * Code change notes:
 * 
 * Author							Change						Date
 *******************************************************************************
 * Jan Källman		Added		2009-10-01
 * Jan Källman		License changed GPL-->LGPL 2011-12-16
 *******************************************************************************/
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Table.PivotTable;
using OfficeOpenXml.Utils;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
namespace OfficeOpenXml.Drawing.Chart;

public partial class ExcelChart
{
	internal static ExcelChart GetChart(ExcelDrawings drawings, XmlNode node/*, XmlNode chartTypeNode*/)
	{
		var chartNode = node.SelectSingleNode("xdr:graphicFrame/a:graphic/a:graphicData/c:chart", drawings.NameSpaceManager);
		if (chartNode != null)
		{
			var drawingRelation = drawings.Part.GetRelationship(chartNode.Attributes["r:id"].Value);
			var uriChart = UriHelper.ResolvePartUri(drawings.UriDrawing, drawingRelation.TargetUri);

			var part = drawings.Part.Package.GetPart(uriChart);
			var chartXml = new XmlDocument();
			LoadXmlSafe(chartXml, part.GetStream());

			ExcelChart topChart = null;
			foreach (XmlElement n in chartXml.SelectSingleNode("c:chartSpace/c:chart/c:plotArea", drawings.NameSpaceManager).ChildNodes)
			{
				if (topChart == null)
				{
					topChart = GetChart(n, drawings, node, uriChart, part, chartXml, null);
					topChart?.PlotArea.ChartTypes.Add(topChart);
				}
				else
				{
					var subChart = GetChart(n, null, null, null, null, null, topChart);
					if (subChart != null)
					{
						topChart.PlotArea.ChartTypes.Add(subChart);
					}
				}
			}

			return topChart;
		}
		else
		{
			return null;
		}
	}
	internal static ExcelChart GetChart(XmlElement chartNode, ExcelDrawings drawings, XmlNode node, Uri uriChart, Packaging.ZipPackagePart part, XmlDocument chartXml, ExcelChart topChart) => topChart == null
		? CreateTopChart(chartNode, drawings, node, uriChart, part, chartXml)
		: CreateSubChart(chartNode, topChart);

	private static ExcelChart CreateTopChart(XmlElement chartNode, ExcelDrawings drawings, XmlNode node, Uri uriChart, Packaging.ZipPackagePart part, XmlDocument chartXml)
	{
		var chart = CreateTopChartInstance(chartNode, drawings, node, uriChart, part, chartXml);

		// Work out the chart type now, while the loaded XML is still as it was read.
		chart?.ResolveChartType();
		return chart;
	}

	private void ResolveChartType() => _ = ChartType;

	private static ExcelChart CreateTopChartInstance(XmlElement chartNode, ExcelDrawings drawings, XmlNode node, Uri uriChart, Packaging.ZipPackagePart part, XmlDocument chartXml) => chartNode.LocalName switch
	{
		"area3DChart" or "areaChart" or "stockChart" => new ExcelChart(drawings, node, uriChart, part, chartXml, chartNode),
		"surface3DChart" or "surfaceChart" => new ExcelSurfaceChart(drawings, node, uriChart, part, chartXml, chartNode),
		"radarChart" => new ExcelRadarChart(drawings, node, uriChart, part, chartXml, chartNode),
		"bubbleChart" => new ExcelBubbleChart(drawings, node, uriChart, part, chartXml, chartNode),
		"barChart" or "bar3DChart" => new ExcelBarChart(drawings, node, uriChart, part, chartXml, chartNode),
		"doughnutChart" => new ExcelDoughnutChart(drawings, node, uriChart, part, chartXml, chartNode),
		"pie3DChart" or "pieChart" => new ExcelPieChart(drawings, node, uriChart, part, chartXml, chartNode),
		"ofPieChart" => new ExcelOfPieChart(drawings, node, uriChart, part, chartXml, chartNode),
		"lineChart" or "line3DChart" => new ExcelLineChart(drawings, node, uriChart, part, chartXml, chartNode),
		"scatterChart" => new ExcelScatterChart(drawings, node, uriChart, part, chartXml, chartNode),
		_ => null,
	};

	// An ofPie sub chart is loaded as a bar chart, as published.
	private static ExcelChart CreateSubChart(XmlElement chartNode, ExcelChart topChart) => chartNode.LocalName switch
	{
		"area3DChart" or "areaChart" or "stockChart" => new ExcelChart(topChart, chartNode),
		"surface3DChart" or "surfaceChart" => new ExcelSurfaceChart(topChart, chartNode),
		"radarChart" => new ExcelRadarChart(topChart, chartNode),
		"bubbleChart" => new ExcelBubbleChart(topChart, chartNode),
		"barChart" or "bar3DChart" or "ofPieChart" => new ExcelBarChart(topChart, chartNode),
		"doughnutChart" => new ExcelDoughnutChart(topChart, chartNode),
		"pie3DChart" or "pieChart" => new ExcelPieChart(topChart, chartNode),
		"lineChart" or "line3DChart" => new ExcelLineChart(topChart, chartNode),
		"scatterChart" => new ExcelScatterChart(topChart, chartNode),
		_ => null,
	};
	internal static ExcelChart GetNewChart(ExcelDrawings drawings, XmlNode drawNode, eChartType chartType, ExcelChart topChart, ExcelPivotTable PivotTableSource) => chartType switch
	{
		eChartType.Pie or eChartType.PieExploded or eChartType.Pie3D or eChartType.PieExploded3D => new ExcelPieChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.BarOfPie or eChartType.PieOfPie => new ExcelOfPieChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.Doughnut or eChartType.DoughnutExploded => new ExcelDoughnutChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.BarClustered or eChartType.BarStacked or eChartType.BarStacked100 or eChartType.BarClustered3D or eChartType.BarStacked3D or eChartType.BarStacked1003D or eChartType.ConeBarClustered or eChartType.ConeBarStacked or eChartType.ConeBarStacked100 or eChartType.CylinderBarClustered or eChartType.CylinderBarStacked or eChartType.CylinderBarStacked100 or eChartType.PyramidBarClustered or eChartType.PyramidBarStacked or eChartType.PyramidBarStacked100 or eChartType.ColumnClustered or eChartType.ColumnStacked or eChartType.ColumnStacked100 or eChartType.Column3D or eChartType.ColumnClustered3D or eChartType.ColumnStacked3D or eChartType.ColumnStacked1003D or eChartType.ConeCol or eChartType.ConeColClustered or eChartType.ConeColStacked or eChartType.ConeColStacked100 or eChartType.CylinderCol or eChartType.CylinderColClustered or eChartType.CylinderColStacked or eChartType.CylinderColStacked100 or eChartType.PyramidCol or eChartType.PyramidColClustered or eChartType.PyramidColStacked or eChartType.PyramidColStacked100 => new ExcelBarChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.XYScatter or eChartType.XYScatterLines or eChartType.XYScatterLinesNoMarkers or eChartType.XYScatterSmooth or eChartType.XYScatterSmoothNoMarkers => new ExcelScatterChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.Line or eChartType.Line3D or eChartType.LineMarkers or eChartType.LineMarkersStacked or eChartType.LineMarkersStacked100 or eChartType.LineStacked or eChartType.LineStacked100 => new ExcelLineChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.Bubble or eChartType.Bubble3DEffect => new ExcelBubbleChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.Radar or eChartType.RadarFilled or eChartType.RadarMarkers => new ExcelRadarChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		eChartType.Surface or eChartType.SurfaceTopView or eChartType.SurfaceTopViewWireframe or eChartType.SurfaceWireframe => new ExcelSurfaceChart(drawings, drawNode, chartType, topChart, PivotTableSource),
		_ => new ExcelChart(drawings, drawNode, chartType, topChart, PivotTableSource),
	};
	public ExcelPivotTable PivotTableSource
	{
		get;
		private set;
	}
	internal void SetPivotSource(ExcelPivotTable pivotTableSource)
	{
		PivotTableSource = pivotTableSource;
		var chart = ChartXml.SelectSingleNode("c:chartSpace/c:chart", NameSpaceManager) as XmlElement;

		var pivotSource = ChartXml.CreateElement("pivotSource", ExcelPackage.schemaChart);
		chart.ParentNode.InsertBefore(pivotSource, chart);
		pivotSource.InnerXml = string.Format("<c:name>[]{0}!{1}</c:name><c:fmtId val=\"0\"/>", PivotTableSource.WorkSheet.Name, pivotTableSource.Name);

		var fmts = ChartXml.CreateElement("pivotFmts", ExcelPackage.schemaChart);
		chart.PrependChild(fmts);
		fmts.InnerXml = "<c:pivotFmt><c:idx val=\"0\"/><c:marker><c:symbol val=\"none\"/></c:marker></c:pivotFmt>";

		Series.AddPivotSerie(pivotTableSource);
	}
	internal override void DeleteMe()
	{
		try
		{
			Part.Package.DeletePart(UriChart);
		}
		catch (Exception ex)
		{
			throw (new InvalidDataException("EPPlus internal error when deleteing chart.", ex));
		}

		base.DeleteMe();
	}
}
