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
	#region "Chart type functions
	internal static bool IsType3D(eChartType chartType) => chartType is eChartType.Area3D or
						eChartType.AreaStacked3D or
						eChartType.AreaStacked1003D or
						eChartType.BarClustered3D or
						eChartType.BarStacked3D or
						eChartType.BarStacked1003D or
						eChartType.Column3D or
						eChartType.ColumnClustered3D or
						eChartType.ColumnStacked3D or
						eChartType.ColumnStacked1003D or
						eChartType.Line3D or
						eChartType.Pie3D or
						eChartType.PieExploded3D or
						eChartType.ConeBarClustered or
						eChartType.ConeBarStacked or
						eChartType.ConeBarStacked100 or
						eChartType.ConeCol or
						eChartType.ConeColClustered or
						eChartType.ConeColStacked or
						eChartType.ConeColStacked100 or
						eChartType.CylinderBarClustered or
						eChartType.CylinderBarStacked or
						eChartType.CylinderBarStacked100 or
						eChartType.CylinderCol or
						eChartType.CylinderColClustered or
						eChartType.CylinderColStacked or
						eChartType.CylinderColStacked100 or
						eChartType.PyramidBarClustered or
						eChartType.PyramidBarStacked or
						eChartType.PyramidBarStacked100 or
						eChartType.PyramidCol or
						eChartType.PyramidColClustered or
						eChartType.PyramidColStacked or
						eChartType.PyramidColStacked100 or
						eChartType.Surface or
						eChartType.SurfaceTopView or
						eChartType.SurfaceTopViewWireframe or
						eChartType.SurfaceWireframe;
	internal protected bool IsType3D() => IsType3D(ChartType);
	protected bool IsTypeLine() => ChartType is eChartType.Line or
				eChartType.LineMarkers or
				eChartType.LineMarkersStacked100 or
				eChartType.LineStacked or
				eChartType.LineStacked100 or
				eChartType.Line3D;
	protected bool IsTypeScatterBubble() => ChartType is eChartType.XYScatter or
				eChartType.XYScatterLines or
				eChartType.XYScatterLinesNoMarkers or
				eChartType.XYScatterSmooth or
				eChartType.XYScatterSmoothNoMarkers or
				eChartType.Bubble or
				eChartType.Bubble3DEffect;
	protected bool IsTypeSurface() => ChartType is eChartType.Surface or
			   eChartType.SurfaceTopView or
			   eChartType.SurfaceTopViewWireframe or
			   eChartType.SurfaceWireframe;
	protected bool IsTypeShape() => ChartType is eChartType.BarClustered3D or
				eChartType.BarStacked3D or
				eChartType.BarStacked1003D or
				eChartType.BarClustered3D or
				eChartType.BarStacked3D or
				eChartType.BarStacked1003D or
				eChartType.Column3D or
				eChartType.ColumnClustered3D or
				eChartType.ColumnStacked3D or
				eChartType.ColumnStacked1003D or
				//ChartType == eChartType.3DPie ||
				//ChartType == eChartType.3DPieExploded ||
				//ChartType == eChartType.Bubble3DEffect ||
				eChartType.ConeBarClustered or
				eChartType.ConeBarStacked or
				eChartType.ConeBarStacked100 or
				eChartType.ConeCol or
				eChartType.ConeColClustered or
				eChartType.ConeColStacked or
				eChartType.ConeColStacked100 or
				eChartType.CylinderBarClustered or
				eChartType.CylinderBarStacked or
				eChartType.CylinderBarStacked100 or
				eChartType.CylinderCol or
				eChartType.CylinderColClustered or
				eChartType.CylinderColStacked or
				eChartType.CylinderColStacked100 or
				eChartType.PyramidBarClustered or
				eChartType.PyramidBarStacked or
				eChartType.PyramidBarStacked100 or
				eChartType.PyramidCol or
				eChartType.PyramidColClustered or
				eChartType.PyramidColStacked or
				eChartType.PyramidColStacked100;
	protected internal bool IsTypePercentStacked() => ChartType is eChartType.AreaStacked100 or
					   eChartType.BarStacked100 or
					   eChartType.BarStacked1003D or
					   eChartType.ColumnStacked100 or
					   eChartType.ColumnStacked1003D or
					   eChartType.ConeBarStacked100 or
					   eChartType.ConeColStacked100 or
					   eChartType.CylinderBarStacked100 or
					   eChartType.CylinderColStacked or
					   eChartType.LineMarkersStacked100 or
					   eChartType.LineStacked100 or
					   eChartType.PyramidBarStacked100 or
					   eChartType.PyramidColStacked100;
	protected internal bool IsTypeStacked() => ChartType is eChartType.AreaStacked or
					   eChartType.AreaStacked3D or
					   eChartType.BarStacked or
					   eChartType.BarStacked3D or
					   eChartType.ColumnStacked3D or
					   eChartType.ColumnStacked or
					   eChartType.ConeBarStacked or
					   eChartType.ConeColStacked or
					   eChartType.CylinderBarStacked or
					   eChartType.CylinderColStacked or
					   eChartType.LineMarkersStacked or
					   eChartType.LineStacked or
					   eChartType.PyramidBarStacked or
					   eChartType.PyramidColStacked;
	protected bool IsTypeClustered() => ChartType is eChartType.BarClustered or
					   eChartType.BarClustered3D or
					   eChartType.ColumnClustered3D or
					   eChartType.ColumnClustered or
					   eChartType.ConeBarClustered or
					   eChartType.ConeColClustered or
					   eChartType.CylinderBarClustered or
					   eChartType.CylinderColClustered or
					   eChartType.PyramidBarClustered or
					   eChartType.PyramidColClustered;
	protected internal bool IsTypePieDoughnut() => ChartType is eChartType.Pie or
					   eChartType.PieExploded or
					   eChartType.PieOfPie or
					   eChartType.Pie3D or
					   eChartType.PieExploded3D or
					   eChartType.BarOfPie or
					   eChartType.Doughnut or
					   eChartType.DoughnutExploded;
	#endregion
	/// <summary>
	/// Get the name of the chart node
	/// </summary>
	/// <returns>The name</returns>
	protected string GetChartNodeText() => ChartType switch
	{
		eChartType.Area3D or eChartType.AreaStacked3D or eChartType.AreaStacked1003D => "c:area3DChart",
		eChartType.Area or eChartType.AreaStacked or eChartType.AreaStacked100 => "c:areaChart",
		eChartType.BarClustered or eChartType.BarStacked or eChartType.BarStacked100 or eChartType.ColumnClustered or eChartType.ColumnStacked or eChartType.ColumnStacked100 => "c:barChart",
		eChartType.BarClustered3D or eChartType.BarStacked3D or eChartType.BarStacked1003D or eChartType.ColumnClustered3D or eChartType.ColumnStacked3D or eChartType.ColumnStacked1003D or eChartType.ConeBarClustered or eChartType.ConeBarStacked or eChartType.ConeBarStacked100 or eChartType.ConeCol or eChartType.ConeColClustered or eChartType.ConeColStacked or eChartType.ConeColStacked100 or eChartType.CylinderBarClustered or eChartType.CylinderBarStacked or eChartType.CylinderBarStacked100 or eChartType.CylinderCol or eChartType.CylinderColClustered or eChartType.CylinderColStacked or eChartType.CylinderColStacked100 or eChartType.PyramidBarClustered or eChartType.PyramidBarStacked or eChartType.PyramidBarStacked100 or eChartType.PyramidCol or eChartType.PyramidColClustered or eChartType.PyramidColStacked or eChartType.PyramidColStacked100 => "c:bar3DChart",
		eChartType.Bubble or eChartType.Bubble3DEffect => "c:bubbleChart",
		eChartType.Doughnut or eChartType.DoughnutExploded => "c:doughnutChart",
		eChartType.Line or eChartType.LineMarkers or eChartType.LineMarkersStacked or eChartType.LineMarkersStacked100 or eChartType.LineStacked or eChartType.LineStacked100 => "c:lineChart",
		eChartType.Line3D => "c:line3DChart",
		eChartType.Pie or eChartType.PieExploded => "c:pieChart",
		eChartType.BarOfPie or eChartType.PieOfPie => "c:ofPieChart",
		eChartType.Pie3D or eChartType.PieExploded3D => "c:pie3DChart",
		eChartType.Radar or eChartType.RadarFilled or eChartType.RadarMarkers => "c:radarChart",
		eChartType.XYScatter or eChartType.XYScatterLines or eChartType.XYScatterLinesNoMarkers or eChartType.XYScatterSmooth or eChartType.XYScatterSmoothNoMarkers => "c:scatterChart",
		eChartType.Surface or eChartType.SurfaceWireframe => "c:surface3DChart",
		eChartType.SurfaceTopView or eChartType.SurfaceTopViewWireframe => "c:surfaceChart",
		eChartType.StockHLC => "c:stockChart",
		_ => throw (new NotImplementedException("Chart type not implemented")),
	};
	/// <summary>
	/// Add a secondary axis
	/// </summary>
	internal void AddAxis()
	{
		var catAx = ChartXml.CreateElement(string.Format("c:{0}", AddAxType()), ExcelPackage.schemaChart);
		int axID;
		if (_axis.Length == 0)
		{
			_plotArea.TopNode.AppendChild(catAx);
			axID = 1;
		}
		else
		{
			_axis[0].TopNode.ParentNode.InsertAfter(catAx, _axis[^1].TopNode);
			axID = int.Parse(_axis[0].Id) < int.Parse(_axis[1].Id) ? int.Parse(_axis[1].Id) + 1 : int.Parse(_axis[0].Id) + 1;
		}

		var valAx = ChartXml.CreateElement("c:valAx", ExcelPackage.schemaChart);
		catAx.ParentNode.InsertAfter(valAx, catAx);

		if (_axis.Length == 0)
		{
			catAx.InnerXml = string.Format("<c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\" /><c:axPos val=\"b\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/>", axID, axID + 1);
			valAx.InnerXml = string.Format("<c:axId val=\"{1}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\" /><c:axPos val=\"l\"/><c:majorGridlines/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{0}\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/>", axID, axID + 1);
			_axis = new ExcelChartAxis[2];
		}
		else
		{
			catAx.InnerXml = string.Format("<c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"1\" /><c:axPos val=\"b\"/><c:tickLblPos val=\"none\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"autoZero\"/>", axID, axID + 1);
			valAx.InnerXml = string.Format("<c:axId val=\"{0}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\" /><c:axPos val=\"r\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{1}\"/><c:crosses val=\"max\"/><c:crossBetween val=\"between\"/>", axID + 1, axID);
			var newAxis = new ExcelChartAxis[_axis.Length + 2];
			Array.Copy(_axis, newAxis, _axis.Length);
			_axis = newAxis;
		}

		_axis[^2] = new ExcelChartAxis(NameSpaceManager, catAx);
		_axis[^1] = new ExcelChartAxis(NameSpaceManager, valAx);
		foreach (var chart in _plotArea.ChartTypes)
		{
			chart._axis = _axis;
		}
	}
	internal void RemoveSecondaryAxis() => throw (new NotImplementedException("Not yet implemented"));
}
