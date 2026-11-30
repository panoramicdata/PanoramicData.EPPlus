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
using System.Drawing;
using System.Globalization;
using System.Xml;
namespace OfficeOpenXml.Style.XmlAccess;

/// <summary>
/// Xml access class xfs records. This is the top level style object.
/// </summary>
public sealed partial class ExcelXfs : StyleXmlHelper
{
	readonly ExcelStyles _styles;
	internal ExcelXfs(XmlNamespaceManager nameSpaceManager, ExcelStyles styles) : base(nameSpaceManager)
	{
		_styles = styles;
		isBuildIn = false;
	}
	internal ExcelXfs(XmlNamespaceManager nsm, XmlNode topNode, ExcelStyles styles) :
		base(nsm, topNode)
	{
		_styles = styles;
		_xfID = GetXmlNodeInt("@xfId");
		if (_xfID == 0)
		{
			isBuildIn = true; //Normal taggen
		}

		_numFmtId = GetXmlNodeInt("@numFmtId");
		_fontId = GetXmlNodeInt("@fontId");
		_fillId = GetXmlNodeInt("@fillId");
		_borderId = GetXmlNodeInt("@borderId");
		_readingOrder = GetReadingOrder(GetXmlNodeString(readingOrderPath));
		_indent = GetXmlNodeInt(indentPath);
		_shrinkToFit = GetXmlNodeString(shrinkToFitPath) == "1";
		_verticalAlignment = GetVerticalAlign(GetXmlNodeString(verticalAlignPath));
		_horizontalAlignment = GetHorizontalAlign(GetXmlNodeString(horizontalAlignPath));
		_wrapText = GetXmlNodeBool(wrapTextPath);
		_textRotation = GetXmlNodeInt(textRotationPath);
		_hidden = GetXmlNodeBool(hiddenPath);
		_locked = GetXmlNodeBool(lockedPath, true);
		_quotePrefix = GetXmlNodeBool(quotePrefixPath);
	}

	private static ExcelReadingOrder GetReadingOrder(string value) => value switch
	{
		"1" => ExcelReadingOrder.LeftToRight,
		"2" => ExcelReadingOrder.RightToLeft,
		_ => ExcelReadingOrder.ContextDependent,
	};

	private static ExcelHorizontalAlignment GetHorizontalAlign(string align)
	{
		if (align == "")
		{
			return ExcelHorizontalAlignment.General;
		}

		align = align[..1].ToUpper(CultureInfo.InvariantCulture) + align[1..];
		try
		{
			return Enum.Parse<ExcelHorizontalAlignment>(align);
		}
		catch
		{
			return ExcelHorizontalAlignment.General;
		}
	}

	private static ExcelVerticalAlignment GetVerticalAlign(string align)
	{
		if (align == "")
		{
			return ExcelVerticalAlignment.Bottom;
		}

		align = align[..1].ToUpper(CultureInfo.InvariantCulture) + align[1..];
		try
		{
			return Enum.Parse<ExcelVerticalAlignment>(align);
		}
		catch
		{
			return ExcelVerticalAlignment.Bottom;
		}
	}
	int _xfID;
	/// <summary>
	/// Style index
	/// </summary>
	public int XfId
	{
		get
		{
			return _xfID;
		}
		set
		{
			_xfID = value;
		}
	}
	#region Internal Properties
	int _numFmtId;
	internal int NumberFormatId
	{
		get
		{
			return _numFmtId;
		}
		set
		{
			_numFmtId = value;
			ApplyNumberFormat = (value > 0);
		}
	}
	int _fontId;
	internal int FontId
	{
		get
		{
			return _fontId;
		}
		set
		{
			_fontId = value;
		}
	}
	int _fillId;
	internal int FillId
	{
		get
		{
			return _fillId;
		}
		set
		{
			_fillId = value;
		}
	}
	int _borderId;
	internal int BorderId
	{
		get
		{
			return _borderId;
		}
		set
		{
			_borderId = value;
		}
	}
	private bool isBuildIn
	{
		get;
		set;
	}
	internal bool ApplyNumberFormat
	{
		get;
		set;
	}
	internal bool ApplyFont
	{
		get;
		set;
	}
	internal bool ApplyFill
	{
		get;
		set;
	}
	internal bool ApplyBorder
	{
		get;
		set;
	}
	internal bool ApplyAlignment
	{
		get;
		set;
	}
	internal bool ApplyProtection
	{
		get;
		set;
	}
	#endregion
	#region Public Properties
	public ExcelStyles Styles { get; private set; }
	/// <summary>
	/// Numberformat properties
	/// </summary>
	public ExcelNumberFormatXml Numberformat => _styles.NumberFormats[_numFmtId < 0 ? 0 : _numFmtId];
	/// <summary>
	/// Font properties
	/// </summary>
	public ExcelFontXml Font => _styles.Fonts[_fontId < 0 ? 0 : _fontId];
	/// <summary>
	/// Fill properties
	/// </summary>
	public ExcelFillXml Fill => _styles.Fills[_fillId < 0 ? 0 : _fillId];
	/// <summary>
	/// Border style properties
	/// </summary>
	public ExcelBorderXml Border => _styles.Borders[_borderId < 0 ? 0 : _borderId];
	const string horizontalAlignPath = "d:alignment/@horizontal";
	ExcelHorizontalAlignment _horizontalAlignment = ExcelHorizontalAlignment.General;
	/// <summary>
	/// Horizontal alignment
	/// </summary>
	public ExcelHorizontalAlignment HorizontalAlignment
	{
		get
		{
			return _horizontalAlignment;
		}
		set
		{
			_horizontalAlignment = value;
		}
	}
	const string verticalAlignPath = "d:alignment/@vertical";
	ExcelVerticalAlignment _verticalAlignment = ExcelVerticalAlignment.Bottom;
	/// <summary>
	/// Vertical alignment
	/// </summary>
	public ExcelVerticalAlignment VerticalAlignment
	{
		get
		{
			return _verticalAlignment;
		}
		set
		{
			_verticalAlignment = value;
		}
	}
	const string wrapTextPath = "d:alignment/@wrapText";
	bool _wrapText;
	/// <summary>
	/// Wraped text
	/// </summary>
	public bool WrapText
	{
		get
		{
			return _wrapText;
		}
		set
		{
			_wrapText = value;
		}
	}
	readonly string textRotationPath = "d:alignment/@textRotation";
	int _textRotation;
	/// <summary>
	/// Text rotation angle
	/// </summary>
	public int TextRotation
	{
		get
		{
			return (_textRotation == int.MinValue ? 0 : _textRotation);
		}
		set
		{
			_textRotation = value;
		}
	}
	const string lockedPath = "d:protection/@locked";
	bool _locked = true;
	/// <summary>
	/// Locked when sheet is protected
	/// </summary>
	public bool Locked
	{
		get
		{
			return _locked;
		}
		set
		{
			_locked = value;
		}
	}
	const string hiddenPath = "d:protection/@hidden";
	bool _hidden;
	/// <summary>
	/// Hide formulas when sheet is protected
	/// </summary>
	public bool Hidden
	{
		get
		{
			return _hidden;
		}
		set
		{
			_hidden = value;
		}
	}
	const string quotePrefixPath = "@quotePrefix";
	bool _quotePrefix;
	/// <summary>
	/// Prefix the formula with a quote.
	/// </summary>
	public bool QuotePrefix
	{
		get
		{
			return _quotePrefix;
		}
		set
		{
			_quotePrefix = value;
		}
	}
	const string readingOrderPath = "d:alignment/@readingOrder";
	ExcelReadingOrder _readingOrder = ExcelReadingOrder.ContextDependent;
	/// <summary>
	/// Readingorder
	/// </summary>
	public ExcelReadingOrder ReadingOrder
	{
		get
		{
			return _readingOrder;
		}
		set
		{
			_readingOrder = value;
		}
	}
	const string shrinkToFitPath = "d:alignment/@shrinkToFit";
	bool _shrinkToFit;
	/// <summary>
	/// Shrink to fit
	/// </summary>
	public bool ShrinkToFit
	{
		get
		{
			return _shrinkToFit;
		}
		set
		{
			_shrinkToFit = value;
		}
	}
	const string indentPath = "d:alignment/@indent";
	int _indent;
	/// <summary>
	/// Indentation
	/// </summary>
	public int Indent
	{
		get
		{
			return (_indent == int.MinValue ? 0 : _indent);
		}
		set
		{
			_indent = value;
		}
	}
	#endregion
	internal override string Id => XfId + "|" + NumberFormatId.ToString() + "|" + FontId.ToString() + "|" + FillId.ToString() + "|" + BorderId.ToString() + VerticalAlignment.ToString() + "|" + HorizontalAlignment.ToString() + "|" + WrapText.ToString() + "|" + ReadingOrder.ToString() + "|" + isBuildIn.ToString() + TextRotation.ToString() + Locked.ToString() + Hidden.ToString() + ShrinkToFit.ToString() + Indent.ToString() + QuotePrefix.ToString();
	internal ExcelXfs Copy() => Copy(_styles);
	internal ExcelXfs Copy(ExcelStyles styles)
	{
		ExcelXfs newXF = new(NameSpaceManager, styles)
		{
			NumberFormatId = _numFmtId,
			FontId = _fontId,
			FillId = _fillId,
			BorderId = _borderId,
			XfId = _xfID,
			ReadingOrder = _readingOrder,
			HorizontalAlignment = _horizontalAlignment,
			VerticalAlignment = _verticalAlignment,
			WrapText = _wrapText,
			ShrinkToFit = _shrinkToFit,
			Indent = _indent,
			TextRotation = _textRotation,
			Locked = _locked,
			Hidden = _hidden,
			QuotePrefix = _quotePrefix
		};
		return newXF;
	}

}