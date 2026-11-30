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
namespace OfficeOpenXml.Drawing.Chart;

/// <summary>
/// Chart type
/// </summary>
public enum eChartType
{
	Area3D = -4098,
	AreaStacked3D = 78,
	AreaStacked1003D = 79,
	BarClustered3D = 60,
	BarStacked3D = 61,
	BarStacked1003D = 62,
	Column3D = -4100,
	ColumnClustered3D = 54,
	ColumnStacked3D = 55,
	ColumnStacked1003D = 56,
	Line3D = -4101,
	Pie3D = -4102,
	PieExploded3D = 70,
	Area = 1,
	AreaStacked = 76,
	AreaStacked100 = 77,
	BarClustered = 57,
	BarOfPie = 71,
	BarStacked = 58,
	BarStacked100 = 59,
	Bubble = 15,
	Bubble3DEffect = 87,
	ColumnClustered = 51,
	ColumnStacked = 52,
	ColumnStacked100 = 53,
	ConeBarClustered = 102,
	ConeBarStacked = 103,
	ConeBarStacked100 = 104,
	ConeCol = 105,
	ConeColClustered = 99,
	ConeColStacked = 100,
	ConeColStacked100 = 101,
	CylinderBarClustered = 95,
	CylinderBarStacked = 96,
	CylinderBarStacked100 = 97,
	CylinderCol = 98,
	CylinderColClustered = 92,
	CylinderColStacked = 93,
	CylinderColStacked100 = 94,
	Doughnut = -4120,
	DoughnutExploded = 80,
	Line = 4,
	LineMarkers = 65,
	LineMarkersStacked = 66,
	LineMarkersStacked100 = 67,
	LineStacked = 63,
	LineStacked100 = 64,
	Pie = 5,
	PieExploded = 69,
	PieOfPie = 68,
	PyramidBarClustered = 109,
	PyramidBarStacked = 110,
	PyramidBarStacked100 = 111,
	PyramidCol = 112,
	PyramidColClustered = 106,
	PyramidColStacked = 107,
	PyramidColStacked100 = 108,
	Radar = -4151,
	RadarFilled = 82,
	RadarMarkers = 81,
	StockHLC = 88,
	StockOHLC = 89,
	StockVHLC = 90,
	StockVOHLC = 91,
	Surface = 83,
	SurfaceTopView = 85,
	SurfaceTopViewWireframe = 86,
	SurfaceWireframe = 84,
	XYScatter = -4169,
	XYScatterLines = 74,
	XYScatterLinesNoMarkers = 75,
	XYScatterSmooth = 72,
	XYScatterSmoothNoMarkers = 73
}
