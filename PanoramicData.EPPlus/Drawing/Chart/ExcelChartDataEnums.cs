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
/// Type of Trendline for a chart
/// </summary>
public enum eTrendLine
{
	/// <summary>
	/// Specifies the trendline shall be an exponential curve in the form
	/// </summary>
	Exponential,
	/// <summary>
	/// Specifies the trendline shall be a logarithmic curve in the form , where log is the natural
	/// </summary>
	Linear,
	/// <summary>
	/// Specifies the trendline shall be a logarithmic curve in the form , where log is the natural
	/// </summary>
	Logarithmic,
	/// <summary>
	/// Specifies the trendline shall be a moving average of period Period
	/// </summary>
	MovingAvgerage,
	/// <summary>
	/// Specifies the trendline shall be a polynomial curve of order Order in the form 
	/// </summary>
	Polynomial,
	/// <summary>
	/// Specifies the trendline shall be a power curve in the form
	/// </summary>
	Power
}
/// <summary>
/// Specifies the possible ways to display blanks
/// </summary>
public enum eDisplayBlanksAs
{
	/// <summary>
	/// Blank values shall be left as a gap
	/// </summary>
	Gap,
	/// <summary>
	/// Blank values shall be spanned with a line (Line charts)
	/// </summary>
	Span,
	/// <summary>
	/// Blank values shall be treated as zero
	/// </summary>
	Zero
}
public enum eSizeRepresents
{
	/// <summary>
	/// Specifies the area of the bubbles shall be proportional to the bubble size value.
	/// </summary>
	Area,
	/// <summary>
	/// Specifies the radius of the bubbles shall be proportional to the bubble size value.
	/// </summary>
	Width
}
