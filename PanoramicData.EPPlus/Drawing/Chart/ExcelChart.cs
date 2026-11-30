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

/// <summary>
/// Base class for Chart object.
/// </summary>
public partial class ExcelChart : ExcelDrawing
{
	const string rootPath = "c:chartSpace/c:chart/c:plotArea";
	protected internal ExcelChartSeries _chartSeries;
	internal ExcelChartAxis[] _axis;
	protected XmlHelper _chartXmlHelper;
	#region "Constructors"
	internal ExcelChart(ExcelDrawings drawings, XmlNode node, eChartType type, bool isPivot) :
		base(drawings, node, "xdr:graphicFrame/xdr:nvGraphicFramePr/xdr:cNvPr/@name")
	{
		ChartType = type;
		CreateNewChart(drawings, type, null);

		Init(drawings, _chartNode);

		_chartSeries = new ExcelChartSeries(this, drawings.NameSpaceManager, _chartNode, isPivot);

		SetTypeProperties();
		LoadAxis();
	}
	internal ExcelChart(ExcelDrawings drawings, XmlNode node, eChartType type, ExcelChart topChart, ExcelPivotTable PivotTableSource) :
		base(drawings, node, "xdr:graphicFrame/xdr:nvGraphicFramePr/xdr:cNvPr/@name")
	{
		ChartType = type;
		CreateNewChart(drawings, type, topChart);

		Init(drawings, _chartNode);

		_chartSeries = new ExcelChartSeries(this, drawings.NameSpaceManager, _chartNode, PivotTableSource != null);
		if (PivotTableSource != null)
		{
			SetPivotSource(PivotTableSource);
		}

		SetTypeProperties();
		if (topChart == null)
		{
			LoadAxis();
		}
		else
		{
			_axis = topChart.Axis;
			if (_axis.Length > 0)
			{
				XAxis = _axis[0];
				YAxis = _axis[1];
			}
		}
	}
	internal ExcelChart(ExcelDrawings drawings, XmlNode node, Uri uriChart, ZipPackagePart part, XmlDocument chartXml, XmlNode chartNode) :
		base(drawings, node, "xdr:graphicFrame/xdr:nvGraphicFramePr/xdr:cNvPr/@name")
	{
		UriChart = uriChart;
		Part = part;
		ChartXml = chartXml;
		_chartNode = chartNode;
		InitChartLoad(drawings, chartNode);
		_chartTypePending = true;
	}
	internal ExcelChart(ExcelChart topChart, XmlNode chartNode) :
		base(topChart._drawings, topChart.TopNode, "xdr:graphicFrame/xdr:nvGraphicFramePr/xdr:cNvPr/@name")
	{
		UriChart = topChart.UriChart;
		Part = topChart.Part;
		ChartXml = topChart.ChartXml;
		_plotArea = topChart.PlotArea;
		_chartNode = chartNode;

		InitChartLoad(topChart._drawings, chartNode);
	}
	private void InitChartLoad(ExcelDrawings drawings, XmlNode chartNode)
	{
		var isPivot = false;
		Init(drawings, chartNode);
		_chartSeries = new ExcelChartSeries(this, drawings.NameSpaceManager, _chartNode, isPivot);
		LoadAxis();
	}

	private void Init(ExcelDrawings drawings, XmlNode chartNode)
	{
		_chartXmlHelper = XmlHelperFactory.Create(drawings.NameSpaceManager, chartNode);
		_chartXmlHelper.SchemaNodeOrder = ["ofPieType", "title", "pivotFmt", "autoTitleDeleted", "view3D", "floor", "sideWall", "backWall", "plotArea", "wireframe", "barDir", "grouping", "scatterStyle", "radarStyle", "varyColors", "ser", "dLbls", "bubbleScale", "showNegBubbles", "dropLines", "upDownBars", "marker", "smooth", "shape", "legend", "plotVisOnly", "dispBlanksAs", "gapWidth", "showDLblsOverMax", "overlap", "bandFmts", "axId", "spPr", "printSettings"];
		WorkSheet = drawings.Worksheet;
	}
	#endregion
	#region "Private functions"
	private void SetTypeProperties()
	{
		/******* Grouping *******/
		if (IsTypeClustered())
		{
			Grouping = eGrouping.Clustered;
		}
		else if (
			IsTypeStacked())
		{
			Grouping = eGrouping.Stacked;
		}
		else if (
		IsTypePercentStacked())
		{
			Grouping = eGrouping.PercentStacked;
		}

		/***** 3D Perspective *****/
		if (IsType3D())
		{
			View3D.RotY = 20;
			View3D.Perspective = 30;    //Default to 30
			if (IsTypePieDoughnut())
			{
				View3D.RotX = 30;
			}
			else
			{
				View3D.RotX = 15;
			}
		}
	}
	private void CreateNewChart(ExcelDrawings drawings, eChartType type, ExcelChart topChart)
	{
		if (topChart == null)
		{
			var graphFrame = TopNode.OwnerDocument.CreateElement("graphicFrame", ExcelPackage.schemaSheetDrawings);
			graphFrame.SetAttribute("macro", "");
			TopNode.AppendChild(graphFrame);
			graphFrame.InnerXml = string.Format("<xdr:nvGraphicFramePr><xdr:cNvPr id=\"{0}\" name=\"Chart 1\" /><xdr:cNvGraphicFramePr /></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\" /> <a:ext cx=\"0\" cy=\"0\" /></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\" />   </a:graphicData>  </a:graphic>", _id);
			TopNode.AppendChild(TopNode.OwnerDocument.CreateElement("clientData", ExcelPackage.schemaSheetDrawings));

			var package = drawings.Worksheet._package.Package;
			UriChart = GetNewUri(package, "/xl/charts/chart{0}.xml");

			ChartXml = new XmlDocument
			{
				PreserveWhitespace = ExcelPackage.preserveWhitespace
			};
			LoadXmlSafe(ChartXml, ChartStartXml(type), Encoding.UTF8);

			// save it to the package
			Part = package.CreatePart(UriChart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", _drawings._package.Compression);

			StreamWriter streamChart = new(Part.GetStream(FileMode.Create, FileAccess.Write));
			ChartXml.Save(streamChart);
			ZipPackage.Flush();

			var chartRelation = drawings.Part.CreateRelationship(UriHelper.GetRelativeUri(drawings.UriDrawing, UriChart), TargetMode.Internal, ExcelPackage.schemaRelationships + "/chart");
			graphFrame.SelectSingleNode("a:graphic/a:graphicData/c:chart", NameSpaceManager).Attributes["r:id"].Value = chartRelation.Id;
			ZipPackage.Flush();
			_chartNode = ChartXml.SelectSingleNode(string.Format("c:chartSpace/c:chart/c:plotArea/{0}", GetChartNodeText()), NameSpaceManager);
		}
		else
		{
			ChartXml = topChart.ChartXml;
			Part = topChart.Part;
			_plotArea = topChart.PlotArea;
			UriChart = topChart.UriChart;
			_axis = topChart._axis;

			var preNode = _plotArea.ChartTypes[^1].ChartNode;
			_chartNode = ChartXml.CreateElement(GetChartNodeText(), ExcelPackage.schemaChart);
			preNode.ParentNode.InsertAfter(_chartNode, preNode);
			if (topChart.Axis.Length == 0)
			{
				AddAxis();
			}

			var serieXML = GetChartSerieStartXml(type, int.Parse(topChart.Axis[0].Id), int.Parse(topChart.Axis[1].Id), topChart.Axis.Length > 2 ? int.Parse(topChart.Axis[2].Id) : -1);
			_chartNode.InnerXml = serieXML;
		}

		GetPositionSize();
	}
	private void LoadAxis()
	{
		var nl = _chartNode.SelectNodes("c:axId", NameSpaceManager);
		List<ExcelChartAxis> l = [];
		foreach (XmlNode node in nl)
		{
			var id = node.Attributes["val"].Value;
			var axNode = ChartXml.SelectNodes(rootPath + string.Format("/*/c:axId[@val=\"{0}\"]", id), NameSpaceManager);
			if (axNode != null && axNode.Count > 1)
			{
				foreach (XmlNode axn in axNode)
				{
					if (axn.ParentNode.LocalName.EndsWith("Ax"))
					{
						var axisNode = axNode[1].ParentNode;
						ExcelChartAxis ax = new(NameSpaceManager, axisNode);
						l.Add(ax);
					}
				}
			}
		}

		_axis = [.. l];

		if (_axis.Length > 0)
		{
			XAxis = _axis[0];
		}

		if (_axis.Length > 1)
		{
			YAxis = _axis[1];
		}
	}
	internal virtual eChartType GetChartType(string name) => name switch
	{
		"area3DChart" => GetGroupedType(eChartType.AreaStacked3D, eChartType.AreaStacked1003D, eChartType.Area3D),
		"areaChart" => GetGroupedType(eChartType.AreaStacked, eChartType.AreaStacked100, eChartType.Area),
		"doughnutChart" => eChartType.Doughnut,
		"pie3DChart" => eChartType.Pie3D,
		"pieChart" => eChartType.Pie,
		"radarChart" => eChartType.Radar,
		"scatterChart" => eChartType.XYScatter,
		"surface3DChart" or "surfaceChart" => eChartType.Surface,
		"stockChart" => eChartType.StockHLC,
		_ => 0,
	};

	private eChartType GetGroupedType(eChartType stacked, eChartType percentStacked, eChartType other) => Grouping switch
	{
		eGrouping.Stacked => stacked,
		eGrouping.PercentStacked => percentStacked,
		_ => other,
	};
	#region "Xml init Functions"
	private string ChartStartXml(eChartType type)
	{
		StringBuilder xml = new();
		var axID = 1;
		var xAxID = 2;
		var serAxID = IsTypeSurface() ? 3 : -1;

		xml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
		xml.AppendFormat("<c:chartSpace xmlns:c=\"{0}\" xmlns:a=\"{1}\" xmlns:r=\"{2}\">", ExcelPackage.schemaChart, ExcelPackage.schemaDrawings, ExcelPackage.schemaRelationships);
		xml.Append("<c:chart>");
		xml.AppendFormat("{0}{1}<c:plotArea><c:layout/>", AddPerspectiveXml(), AddSurfaceXml());

		var chartNodeText = GetChartNodeText();
		xml.AppendFormat("<{0}>", chartNodeText);
		xml.Append(GetChartSerieStartXml(type, axID, xAxID, serAxID));
		xml.AppendFormat("</{0}>", chartNodeText);

		//Axis
		if (!IsTypePieDoughnut())
		{
			if (IsTypeScatterBubble())
			{
				xml.AppendFormat("<c:valAx><c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"autoZero\"/></c:valAx>", axID, xAxID);
			}
			else
			{
				xml.AppendFormat("<c:catAx><c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/></c:catAx>", axID, xAxID);
			}

			xml.AppendFormat("<c:valAx><c:axId val=\"{1}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:majorGridlines/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{0}\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/></c:valAx>", axID, xAxID);
			if (serAxID == 3) //Sureface Chart
			{
				xml.AppendFormat("<c:serAx><c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"autoZero\"/></c:serAx>", serAxID, xAxID);
			}
		}

		xml.Append("</c:plotArea><c:legend><c:legendPos val=\"r\"/><c:layout/><c:overlay val=\"0\" /></c:legend><c:plotVisOnly val=\"1\"/></c:chart>");

		xml.Append("<c:printSettings><c:headerFooter/><c:pageMargins b=\"0.75\" l=\"0.7\" r=\"0.7\" t=\"0.75\" header=\"0.3\" footer=\"0.3\"/><c:pageSetup/></c:printSettings></c:chartSpace>");
		return xml.ToString();
	}

	private string GetChartSerieStartXml(eChartType type, int axID, int xAxID, int serAxID)
	{
		StringBuilder xml = new();

		xml.Append(AddScatterType(type));
		xml.Append(AddRadarType(type));
		xml.Append(AddBarDir());
		xml.Append(AddGrouping());
		xml.Append(AddVaryColors());
		xml.Append(AddHasMarker(type));
		xml.Append(AddShape());
		xml.Append(AddFirstSliceAng(type));
		xml.Append(AddHoleSize(type));
		if (ChartType is eChartType.BarStacked100 or
			eChartType.BarStacked or
			eChartType.ColumnStacked or
			eChartType.ColumnStacked100)
		{
			xml.Append("<c:overlap val=\"100\"/>");
		}

		if (IsTypeSurface())
		{
			xml.Append("<c:bandFmts/>");
		}

		xml.Append(AddAxisId(axID, xAxID, serAxID));

		return xml.ToString();
	}
	private string AddAxisId(int axID, int xAxID, int serAxID)
	{
		if (!IsTypePieDoughnut())
		{
			return IsTypeSurface()
				? string.Format("<c:axId val=\"{0}\"/><c:axId val=\"{1}\"/><c:axId val=\"{2}\"/>", axID, xAxID, serAxID)
				: string.Format("<c:axId val=\"{0}\"/><c:axId val=\"{1}\"/>", axID, xAxID);
		}
		else
		{
			return "";
		}
	}
	private string AddAxType() => ChartType is eChartType.XYScatter or eChartType.XYScatterLines or eChartType.XYScatterLinesNoMarkers or eChartType.XYScatterSmooth or eChartType.XYScatterSmoothNoMarkers or eChartType.Bubble or eChartType.Bubble3DEffect ? "valAx" : "catAx";
	private static string AddScatterType(eChartType type) => type is eChartType.XYScatter or
			eChartType.XYScatterLines or
			eChartType.XYScatterLinesNoMarkers or
			eChartType.XYScatterSmooth or
			eChartType.XYScatterSmoothNoMarkers
			? "<c:scatterStyle val=\"\" />"
			: "";
	private static string AddRadarType(eChartType type) => type is eChartType.Radar or
			eChartType.RadarFilled or
			eChartType.RadarMarkers
			? "<c:radarStyle val=\"\" />"
			: "";
	private string AddGrouping() =>
		IsTypeShape() || IsTypeLine() ? "<c:grouping val=\"standard\"/>" : "";
	private static string AddHoleSize(eChartType type) => type is eChartType.Doughnut or
			eChartType.DoughnutExploded
			? "<c:holeSize val=\"50\" />"
			: "";
	private static string AddFirstSliceAng(eChartType type) => type is eChartType.Doughnut or
			eChartType.DoughnutExploded
			? "<c:firstSliceAng val=\"0\" />"
			: "";
	private string AddVaryColors() => IsTypePieDoughnut() ? "<c:varyColors val=\"1\" />" : "<c:varyColors val=\"0\" />";
	private static string AddHasMarker(eChartType type) => type is eChartType.LineMarkers or
			eChartType.LineMarkersStacked or
			eChartType.LineMarkersStacked100
			? "<c:marker val=\"1\"/>"
			: "";
	private string AddShape() => IsTypeShape() ? "<c:shape val=\"box\" />" : "";
	private string AddBarDir() => IsTypeShape() ? "<c:barDir val=\"col\" />" : "";
	private string AddPerspectiveXml() =>
		IsType3D() ? "<c:view3D><c:perspective val=\"30\" /></c:view3D>" : "";
	private string AddSurfaceXml() => IsTypeSurface() ? AddSurfacePart("floor") + AddSurfacePart("sideWall") + AddSurfacePart("backWall") : "";

	private static string AddSurfacePart(string name) => string.Format("<c:{0}><c:thickness val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr></c:{0}>", name);
	#endregion
	#endregion
}
