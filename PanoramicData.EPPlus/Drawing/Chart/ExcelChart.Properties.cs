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
	#region "Properties"
	/// <summary>
	/// Reference to the worksheet
	/// </summary>
	public ExcelWorksheet WorkSheet { get; internal set; }
	/// <summary>
	/// The chart xml document
	/// </summary>
	public XmlDocument ChartXml { get; internal set; }
	/// <summary>
	/// Type of chart
	/// </summary>
	public eChartType ChartType
	{
		get
		{
			// A loaded chart works out its type on first use, once the derived chart has finished constructing.
			if (_chartTypePending)
			{
				_chartTypePending = false;
				_chartType = GetChartType(_chartNode.LocalName);
			}

			return _chartType;
		}
		internal set
		{
			_chartTypePending = false;
			_chartType = value;
		}
	}
	private eChartType _chartType;
	private bool _chartTypePending;
	internal protected XmlNode _chartNode;
	internal XmlNode ChartNode => _chartNode;
	/// <summary>
	/// Titel of the chart
	/// </summary>
	public ExcelChartTitle Title
	{
		get
		{
			_title ??= new ExcelChartTitle(NameSpaceManager, ChartXml.SelectSingleNode("c:chartSpace/c:chart", NameSpaceManager));

			return _title;
		}
	}
	/// <summary>
	/// Chart series
	/// </summary>
	public virtual ExcelChartSeries Series => _chartSeries;
	/// <summary>
	/// An array containg all axis of all Charttypes
	/// </summary>
	public ExcelChartAxis[] Axis => _axis;
	/// <summary>
	/// The XAxis
	/// </summary>
	public ExcelChartAxis XAxis
	{
		get;
		private set;
	}
	/// <summary>
	/// The YAxis
	/// </summary>
	public ExcelChartAxis YAxis
	{
		get;
		private set;
	}
	bool _secondaryAxis;
	/// <summary>
	/// If true the charttype will use the secondary axis.
	/// The chart must contain a least one other charttype that uses the primary axis.
	/// </summary>
	public bool UseSecondaryAxis
	{
		get
		{
			return _secondaryAxis;
		}
		set
		{
			if (_secondaryAxis != value)
			{
				if (value)
				{
					if (IsTypePieDoughnut())
					{
						throw (new InvalidOperationException("Pie charts do not support axis"));
					}
					else if (HasPrimaryAxis() == false)
					{
						throw (new InvalidOperationException("Can't set to secondary axis when no serie uses the primary axis"));
					}

					if (Axis.Length == 2)
					{
						AddAxis();
					}

					var nl = ChartNode.SelectNodes("c:axId", NameSpaceManager);
					nl[0].Attributes["val"].Value = Axis[2].Id;
					nl[1].Attributes["val"].Value = Axis[3].Id;
					XAxis = Axis[2];
					YAxis = Axis[3];
				}
				else
				{
					var nl = ChartNode.SelectNodes("c:axId", NameSpaceManager);
					nl[0].Attributes["val"].Value = Axis[0].Id;
					nl[1].Attributes["val"].Value = Axis[1].Id;
					XAxis = Axis[0];
					YAxis = Axis[1];
				}

				_secondaryAxis = value;
			}
		}
	}
	/// <summary>
	/// The build-in chart styles. 
	/// </summary>
	public eChartStyle Style
	{
		get
		{
			var node = ChartXml.SelectSingleNode("c:chartSpace/c:style/@val", NameSpaceManager);
			if (node == null)
			{
				return eChartStyle.None;
			}
			else
			{
				return int.TryParse(node.Value, NumberStyles.Number, CultureInfo.InvariantCulture, out var v) ? (eChartStyle)v : eChartStyle.None;
			}

		}
		set
		{
			if (value == eChartStyle.None)
			{
				var element = ChartXml.SelectSingleNode("c:chartSpace/c:style", NameSpaceManager) as XmlElement;
				element?.ParentNode.RemoveChild(element);
			}
			else
			{
				var element = ChartXml.CreateElement("c:style", ExcelPackage.schemaChart);
				element.SetAttribute("val", ((int)value).ToString());
				var parent = ChartXml.SelectSingleNode("c:chartSpace", NameSpaceManager) as XmlElement;
				parent.InsertBefore(element, parent.SelectSingleNode("c:chart", NameSpaceManager));
			}
		}
	}
	const string _roundedCornersPath = "../../../c:roundedCorners/@val";
	/// <summary>
	/// Border rounded corners
	/// </summary>
	public bool RoundedCorners
	{
		get
		{
			return _chartXmlHelper.GetXmlNodeBool(_roundedCornersPath);
		}
		set
		{
			_chartXmlHelper.SetXmlNodeBool(_roundedCornersPath, value);
		}
	}
	const string _plotVisibleOnlyPath = "../../c:plotVisOnly/@val";
	/// <summary>
	/// Show data in hidden rows and columns
	/// </summary>
	public bool ShowHiddenData
	{
		get
		{
			//!!Inverted value!!
			return !_chartXmlHelper.GetXmlNodeBool(_plotVisibleOnlyPath);
		}
		set
		{
			//!!Inverted value!!
			_chartXmlHelper.SetXmlNodeBool(_plotVisibleOnlyPath, !value);
		}
	}
	const string _displayBlanksAsPath = "../../c:dispBlanksAs/@val";
	/// <summary>
	/// Specifies the possible ways to display blanks
	/// </summary>
	public eDisplayBlanksAs DisplayBlanksAs
	{
		get
		{
			var v = _chartXmlHelper.GetXmlNodeString(_displayBlanksAsPath);
			if (string.IsNullOrEmpty(v))
			{
				return eDisplayBlanksAs.Zero; //Issue 14715 Changed in Office 2010-?
			}
			else
			{
				return Enum.Parse<eDisplayBlanksAs>(v, true);
			}
		}
		set
		{
			_chartSeries.SetXmlNodeString(_displayBlanksAsPath, value.ToString().ToLower(CultureInfo.InvariantCulture));
		}
	}
	const string _showDLblsOverMax = "../../c:showDLblsOverMax/@val";
	/// <summary>
	/// Specifies data labels over the maximum of the chart shall be shown
	/// </summary>
	public bool ShowDataLabelsOverMaximum
	{
		get
		{
			return _chartXmlHelper.GetXmlNodeBool(_showDLblsOverMax, true);
		}
		set
		{
			_chartXmlHelper.SetXmlNodeBool(_showDLblsOverMax, value, true);
		}
	}
	private bool HasPrimaryAxis()
	{
		if (_plotArea.ChartTypes.Count == 1)
		{
			return false;
		}

		foreach (var chart in _plotArea.ChartTypes)
		{
			if (chart != this)
			{
				if (chart.UseSecondaryAxis == false && chart.IsTypePieDoughnut() == false)
				{
					return true;
				}
			}
		}

		return false;
	}
	/// <summary>
	/// Remove all axis that are not used any more
	/// </summary>
	/// <param name="excelChartAxis"></param>
	private void CheckRemoveAxis(ExcelChartAxis excelChartAxis)
	{
		if (ExistsAxis(excelChartAxis))
		{
			//Remove the axis
			var newAxis = new ExcelChartAxis[Axis.Length - 1];
			var pos = 0;
			foreach (var ax in Axis)
			{
				if (ax != excelChartAxis)
				{
					newAxis[pos] = ax;
				}
			}

			//Update all charttypes.
			foreach (var chartType in _plotArea.ChartTypes)
			{
				chartType._axis = newAxis;
			}
		}
	}

	private bool ExistsAxis(ExcelChartAxis excelChartAxis)
	{
		foreach (var chartType in _plotArea.ChartTypes)
		{
			if (chartType != this)
			{
				if (chartType.XAxis.AxisPosition == excelChartAxis.AxisPosition ||
				   chartType.YAxis.AxisPosition == excelChartAxis.AxisPosition)
				{
					//The axis exists
					return true;
				}
			}
		}

		return false;
	}
	ExcelChartPlotArea _plotArea;
	/// <summary>
	/// Plotarea
	/// </summary>
	public ExcelChartPlotArea PlotArea
	{
		get
		{
			_plotArea ??= new ExcelChartPlotArea(NameSpaceManager, ChartXml.SelectSingleNode("c:chartSpace/c:chart/c:plotArea", NameSpaceManager), this);

			return _plotArea;
		}
	}
	ExcelChartLegend _legend;
	/// <summary>
	/// Legend
	/// </summary>
	public ExcelChartLegend Legend
	{
		get
		{
			_legend ??= new ExcelChartLegend(NameSpaceManager, ChartXml.SelectSingleNode("c:chartSpace/c:chart/c:legend", NameSpaceManager), this);

			return _legend;
		}

	}
	ExcelDrawingBorder _border;
	/// <summary>
	/// Border
	/// </summary>
	public ExcelDrawingBorder Border
	{
		get
		{
			_border ??= new ExcelDrawingBorder(NameSpaceManager, ChartXml.SelectSingleNode("c:chartSpace", NameSpaceManager), "c:spPr/a:ln");

			return _border;
		}
	}
	ExcelDrawingFill _fill;
	/// <summary>
	/// Fill
	/// </summary>
	public ExcelDrawingFill Fill
	{
		get
		{
			_fill ??= new ExcelDrawingFill(NameSpaceManager, ChartXml.SelectSingleNode("c:chartSpace", NameSpaceManager), "c:spPr");

			return _fill;
		}
	}
	/// <summary>
	/// 3D-settings
	/// </summary>
	public ExcelView3D View3D => IsType3D()
				? new ExcelView3D(NameSpaceManager, ChartXml.SelectSingleNode("//c:view3D", NameSpaceManager))
				: throw (new InvalidOperationException("Charttype does not support 3D"));
	readonly string _groupingPath = "c:grouping/@val";
	public eGrouping Grouping
	{
		get
		{
			return GetGroupingEnum(_chartXmlHelper.GetXmlNodeString(_groupingPath));
		}
		internal set
		{
			_chartXmlHelper.SetXmlNodeString(_groupingPath, GetGroupingText(value));
		}
	}
	readonly string _varyColorsPath = "c:varyColors/@val";
	/// <summary>
	/// If the chart has only one serie this varies the colors for each point.
	/// </summary>
	public bool VaryColors
	{
		get
		{
			return _chartXmlHelper.GetXmlNodeBool(_varyColorsPath);
		}
		set
		{
			if (value)
			{
				_chartXmlHelper.SetXmlNodeString(_varyColorsPath, "1");
			}
			else
			{
				_chartXmlHelper.SetXmlNodeString(_varyColorsPath, "0");
			}
		}
	}
	internal Packaging.ZipPackagePart Part { get; set; }
	/// <summary>
	/// Package internal URI
	/// </summary>
	internal Uri UriChart { get; set; }
	internal new static string Id => "";
	ExcelChartTitle _title;
	#endregion
	#region "Grouping Enum Translation"
	private static string GetGroupingText(eGrouping grouping) => grouping switch
	{
		eGrouping.Clustered => "clustered",
		eGrouping.Stacked => "stacked",
		eGrouping.PercentStacked => "percentStacked",
		_ => "standard",
	};
	private static eGrouping GetGroupingEnum(string grouping) => grouping switch
	{
		"stacked" => eGrouping.Stacked,
		"percentStacked" => eGrouping.PercentStacked,
		//"clustered":               
		_ => eGrouping.Clustered,
	};
	#endregion
}
