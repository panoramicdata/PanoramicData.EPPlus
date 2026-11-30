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
 * ******************************************************************************
 * Jan Källman		                Initial Release		        2009-10-01
 * Jan Källman		License changed GPL-->LGPL 2011-12-16
 *******************************************************************************/
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
namespace OfficeOpenXml.Style.XmlAccess;

/// <summary>
/// Xml access class for number formats
/// </summary>
public sealed class ExcelNumberFormatXml : StyleXmlHelper
{
	internal ExcelNumberFormatXml(XmlNamespaceManager nameSpaceManager) : base(nameSpaceManager)
	{

	}
	internal ExcelNumberFormatXml(XmlNamespaceManager nameSpaceManager, bool buildIn) : base(nameSpaceManager)
	{
		BuildIn = buildIn;
	}
	internal ExcelNumberFormatXml(XmlNamespaceManager nsm, XmlNode topNode) :
		base(nsm, topNode)
	{
		_numFmtId = GetXmlNodeInt("@numFmtId");
		_format = GetXmlNodeString("@formatCode");
	}
	public bool BuildIn { get; private set; }
	int _numFmtId;
	/// <summary>
	/// Id for number format
	/// 
	/// Build in ID's
	/// 
	/// 0   General 
	/// 1   0 
	/// 2   0.00 
	/// 3   #,##0 
	/// 4   #,##0.00 
	/// 9   0% 
	/// 10  0.00% 
	/// 11  0.00E+00 
	/// 12  # ?/? 
	/// 13  # ??/?? 
	/// 14  mm-dd-yy 
	/// 15  d-mmm-yy 
	/// 16  d-mmm 
	/// 17  mmm-yy 
	/// 18  h:mm AM/PM 
	/// 19  h:mm:ss AM/PM 
	/// 20  h:mm 
	/// 21  h:mm:ss 
	/// 22  m/d/yy h:mm 
	/// 37  #,##0 ;(#,##0) 
	/// 38  #,##0 ;[Red](#,##0) 
	/// 39  #,##0.00;(#,##0.00) 
	/// 40  #,##0.00;[Red](#,##0.00) 
	/// 45  mm:ss 
	/// 46  [h]:mm:ss 
	/// 47  mmss.0 
	/// 48  ##0.0E+0 
	/// 49  @
	/// </summary>            
	public int NumFmtId
	{
		get
		{
			return _numFmtId;
		}
		set
		{
			_numFmtId = value;
		}
	}
	internal override string Id => _format;
	const string fmtPath = "@formatCode";
	string _format = string.Empty;
	public string Format
	{
		get
		{
			return _format;
		}
		set
		{
			_numFmtId = ExcelNumberFormat.GetFromBuildIdFromFormat(value);
			_format = value;
		}
	}
	internal static string GetNewID(int NumFmtId, string Format)
	{

		if (NumFmtId < 0)
		{
			NumFmtId = ExcelNumberFormat.GetFromBuildIdFromFormat(Format);
		}

		return NumFmtId.ToString();
	}

	internal static void AddBuildIn(XmlNamespaceManager NameSpaceManager, ExcelStyleCollection<ExcelNumberFormatXml> NumberFormats)
	{
		NumberFormats.Add("General", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 0, Format = "General" });
		NumberFormats.Add("0", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 1, Format = "0" });
		NumberFormats.Add("0.00", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 2, Format = "0.00" });
		NumberFormats.Add("#,##0", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 3, Format = "#,##0" });
		NumberFormats.Add("#,##0.00", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 4, Format = "#,##0.00" });
		NumberFormats.Add("0%", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 9, Format = "0%" });
		NumberFormats.Add("0.00%", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 10, Format = "0.00%" });
		NumberFormats.Add("0.00E+00", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 11, Format = "0.00E+00" });
		NumberFormats.Add("# ?/?", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 12, Format = "# ?/?" });
		NumberFormats.Add("# ??/??", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 13, Format = "# ??/??" });
		NumberFormats.Add("mm-dd-yy", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 14, Format = "mm-dd-yy" });
		NumberFormats.Add("d-mmm-yy", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 15, Format = "d-mmm-yy" });
		NumberFormats.Add("d-mmm", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 16, Format = "d-mmm" });
		NumberFormats.Add("mmm-yy", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 17, Format = "mmm-yy" });
		NumberFormats.Add("h:mm AM/PM", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 18, Format = "h:mm AM/PM" });
		NumberFormats.Add("h:mm:ss AM/PM", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 19, Format = "h:mm:ss AM/PM" });
		NumberFormats.Add("h:mm", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 20, Format = "h:mm" });
		NumberFormats.Add("h:mm:ss", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 21, Format = "h:mm:ss" });
		NumberFormats.Add("m/d/yy h:mm", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 22, Format = "m/d/yy h:mm" });
		NumberFormats.Add("#,##0 ;(#,##0)", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 37, Format = "#,##0 ;(#,##0)" });
		NumberFormats.Add("#,##0 ;[Red](#,##0)", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 38, Format = "#,##0 ;[Red](#,##0)" });
		NumberFormats.Add("#,##0.00;(#,##0.00)", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 39, Format = "#,##0.00;(#,##0.00)" });
		NumberFormats.Add("#,##0.00;[Red](#,##0.00)", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 40, Format = "#,##0.00;[Red](#,##0.00)" });
		NumberFormats.Add("mm:ss", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 45, Format = "mm:ss" });
		NumberFormats.Add("[h]:mm:ss", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 46, Format = "[h]:mm:ss" });
		NumberFormats.Add("mmss.0", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 47, Format = "mmss.0" });
		NumberFormats.Add("##0.0", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 48, Format = "##0.0" });
		NumberFormats.Add("@", new ExcelNumberFormatXml(NameSpaceManager, true) { NumFmtId = 49, Format = "@" });

		NumberFormats.NextId = 164; //Start for custom formats.
	}

	internal override XmlNode CreateXmlNode(XmlNode topNode)
	{
		TopNode = topNode;
		SetXmlNodeString("@numFmtId", NumFmtId.ToString());
		SetXmlNodeString("@formatCode", Format);
		return TopNode;
	}

	internal enum eFormatType
	{
		Unknown = 0,
		Number = 1,
		DateTime = 2,
	}
	ExcelFormatTranslator _translator;
	internal ExcelFormatTranslator FormatTranslator
	{
		get
		{
			_translator ??= new ExcelFormatTranslator(Format, NumFmtId);

			return _translator;
		}
	}
}
