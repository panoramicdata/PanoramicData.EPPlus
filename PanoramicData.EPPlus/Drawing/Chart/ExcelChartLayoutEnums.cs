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
/// Bar or column
/// </summary>
public enum eDirection
{
	Column,
	Bar
}
/// <summary>
/// How the series are grouped
/// </summary>
public enum eGrouping
{
	Standard,
	Clustered,
	Stacked,
	PercentStacked
}
/// <summary>
/// Shape for bar charts
/// </summary>
public enum eShape
{
	Box,
	Cone,
	ConeToMax,
	Cylinder,
	Pyramid,
	PyramidToMax
}
/// <summary>
/// Smooth or lines markers
/// </summary>
public enum eScatterStyle
{
	LineMarker,
	SmoothMarker,
}
public enum eRadarStyle
{
	/// <summary>
	/// Specifies that the radar chart shall be filled and have lines but no markers.
	/// </summary>
	Filled,
	/// <summary>
	/// Specifies that the radar chart shall have lines and markers but no fill.
	/// </summary>
	Marker,
	/// <summary>
	/// Specifies that the radar chart shall have lines but no markers and no fill.
	/// </summary>
	Standard
}
/// <summary>
/// Bar or pie
/// </summary>
public enum ePieType
{
	Bar,
	Pie
}
