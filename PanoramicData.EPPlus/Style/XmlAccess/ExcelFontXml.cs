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
using System.Drawing;
using System.Globalization;
using System.Xml;
namespace OfficeOpenXml.Style.XmlAccess;

/// <summary>
/// Xml access class for fonts
/// </summary>
public sealed class ExcelFontXml : StyleXmlHelper
{
	internal ExcelFontXml(XmlNamespaceManager nameSpaceManager)
		: base(nameSpaceManager)
	{
		_name = "";
		_size = 0;
		_family = int.MinValue;
		_scheme = "";
		_color = _color = new ExcelColorXml(NameSpaceManager);
		_bold = false;
		_italic = false;
		_strike = false;
		_underlineType = ExcelUnderLineType.None;
		_verticalAlign = "";
	}
	internal ExcelFontXml(XmlNamespaceManager nsm, XmlNode topNode) :
		base(nsm, topNode)
	{
		_name = GetXmlNodeString(namePath);
		_size = (float)GetXmlNodeDecimal(sizePath);
		_family = GetXmlNodeIntNull(familyPath) ?? int.MinValue;
		_scheme = GetXmlNodeString(schemePath);
		_color = new ExcelColorXml(nsm, topNode.SelectSingleNode(_colorPath, nsm));
		_bold = GetBoolValue(topNode.SelectSingleNode(boldPath, nsm));
		_italic = GetBoolValue(topNode.SelectSingleNode(italicPath, nsm));
		_strike = GetBoolValue(topNode.SelectSingleNode(strikePath, nsm));
		_verticalAlign = GetXmlNodeString(verticalAlignPath);
		if (topNode.SelectSingleNode(underLinedPath, NameSpaceManager) != null)
		{
			var ut = GetXmlNodeString(underLinedPath + "/@val");
			if (ut == "")
			{
				_underlineType = ExcelUnderLineType.Single;
			}
			else
			{
				_underlineType = Enum.Parse<ExcelUnderLineType>(ut, true);
			}
		}
		else
		{
			_underlineType = ExcelUnderLineType.None;
		}
	}

	internal override string Id => Name + "|" + Size + "|" + Family + "|" + Color.Id + "|" + Scheme + "|" + Bold.ToString() + "|" + Italic.ToString() + "|" + Strike.ToString() + "|" + VerticalAlign + "|" + UnderLineType.ToString();
	const string namePath = "d:name/@val";
	string _name;
	/// <summary>
	/// The name of the font
	/// </summary>
	public string Name
	{
		get
		{
			return _name;
		}
		set
		{
			Scheme = "";        //Reset schema to avoid corrupt file if unsupported font is selected.
			_name = value;
		}
	}
	const string sizePath = "d:sz/@val";
	float _size;
	/// <summary>
	/// Font size
	/// </summary>
	public float Size
	{
		get
		{
			return _size;
		}
		set
		{
			_size = value;
		}
	}
	const string familyPath = "d:family/@val";
	int _family;
	/// <summary>
	/// Font family
	/// </summary>
	public int Family
	{
		get
		{
			return _family == int.MinValue ? 0 : _family;
		}
		set
		{
			_family = value;
		}
	}
	ExcelColorXml _color;
	const string _colorPath = "d:color";
	/// <summary>
	/// Text color
	/// </summary>
	public ExcelColorXml Color
	{
		get
		{
			return _color;
		}
		internal set
		{
			_color = value;
		}
	}
	const string schemePath = "d:scheme/@val";
	string _scheme = "";
	/// <summary>
	/// Font Scheme
	/// </summary>
	public string Scheme
	{
		get
		{
			return _scheme;
		}
		private set
		{
			_scheme = value;
		}
	}
	const string boldPath = "d:b";
	bool _bold;
	/// <summary>
	/// If the font is bold
	/// </summary>
	public bool Bold
	{
		get
		{
			return _bold;
		}
		set
		{
			_bold = value;
		}
	}
	const string italicPath = "d:i";
	bool _italic;
	/// <summary>
	/// If the font is italic
	/// </summary>
	public bool Italic
	{
		get
		{
			return _italic;
		}
		set
		{
			_italic = value;
		}
	}
	const string strikePath = "d:strike";
	bool _strike;
	/// <summary>
	/// If the font is striked out
	/// </summary>
	public bool Strike
	{
		get
		{
			return _strike;
		}
		set
		{
			_strike = value;
		}
	}
	const string underLinedPath = "d:u";
	/// <summary>
	/// If the font is underlined.
	/// When set to true a the text is underlined with a single line
	/// </summary>
	public bool UnderLine
	{
		get
		{
			return UnderLineType != ExcelUnderLineType.None;
		}
		set
		{
			_underlineType = value ? ExcelUnderLineType.Single : ExcelUnderLineType.None;
		}
	}
	ExcelUnderLineType _underlineType;
	/// <summary>
	/// If the font is underlined
	/// </summary>
	public ExcelUnderLineType UnderLineType
	{
		get
		{
			return _underlineType;
		}
		set
		{
			_underlineType = value;
		}
	}
	const string verticalAlignPath = "d:vertAlign/@val";
	string _verticalAlign;
	/// <summary>
	/// Vertical aligned
	/// </summary>
	public string VerticalAlign
	{
		get
		{
			return _verticalAlign;
		}
		set
		{
			_verticalAlign = value;
		}
	}
	public static float GetFontHeight(string name, float size)
	{
		name = name.StartsWith("@") ? name[1..] : name;
		return FontSize.FontHeights.ContainsKey(name) ? GetHeightByName(name, size) : GetHeightByName("Calibri", size);
	}

	[SuppressMessage("Major Bug", "S1244:Floating point numbers should not be tested for equality", Justification = "Sizes are exact table keys and -1 or MaxValue are sentinels, so exact comparison is intended.")]
	private static float GetHeightByName(string name, float size)
	{
		var heights = FontSize.FontHeights[name];
		if (heights.TryGetValue(size, out var value))
		{
			return value.Height;
		}

		var (min, max) = FindNearestSizes(heights.Keys, size);
		if (min == max || max == float.MaxValue)
		{
			return Convert.ToSingle(heights[min].Height);
		}

		return min == -1
			? Convert.ToSingle(heights[max].Height)
			: Convert.ToSingle(heights[min].Height + (heights[max].Height - heights[min].Height) * ((size - min) / (max - min)));
	}

	private static (float Min, float Max) FindNearestSizes(IEnumerable<float> sizes, float size)
	{
		float min = -1, max = float.MaxValue;
		foreach (var key in sizes)
		{
			if (min < key && key < size)
			{
				min = key;
			}

			if (max > key && key > size)
			{
				max = key;
			}
		}

		return (min, max);
	}
	internal ExcelFontXml Copy()
	{
		ExcelFontXml newFont = new(NameSpaceManager)
		{
			Name = _name,
			Size = _size,
			Family = _family,
			Scheme = _scheme,
			Bold = _bold,
			Italic = _italic,
			UnderLineType = _underlineType,
			Strike = _strike,
			VerticalAlign = _verticalAlign,
			Color = Color.Copy()
		};
		return newFont;
	}
	internal override XmlNode CreateXmlNode(XmlNode topElement)
	{
		TopNode = topElement;

		SetFlagNode(boldPath, _bold);
		SetFlagNode(italicPath, _italic);
		SetFlagNode(strikePath, _strike);

		SetUnderlineNode();

		if (_verticalAlign != "")
		{
			SetXmlNodeString(verticalAlignPath, _verticalAlign);
		}

		if (_size > 0)
		{
			SetXmlNodeString(sizePath, _size.ToString(CultureInfo.InvariantCulture));
		}

		if (_color.Exists)
		{
			CreateNode(_colorPath);
			TopNode.AppendChild(_color.CreateXmlNode(TopNode.SelectSingleNode(_colorPath, NameSpaceManager)));
		}

		if (!string.IsNullOrEmpty(_name))
		{
			SetXmlNodeString(namePath, _name);
		}

		if (_family > int.MinValue)
		{
			SetXmlNodeString(familyPath, _family.ToString());
		}

		if (_scheme != "")
		{
			SetXmlNodeString(schemePath, _scheme);
		}

		return TopNode;
	}

	private void SetUnderlineNode()
	{
		if (_underlineType == ExcelUnderLineType.None)
		{
			DeleteAllNode(underLinedPath);
		}
		else if (_underlineType == ExcelUnderLineType.Single)
		{
			CreateNode(underLinedPath);
		}
		else
		{
			var v = _underlineType.ToString();
			SetXmlNodeString(underLinedPath + "/@val", v[..1].ToLower(CultureInfo.InvariantCulture) + v[1..]);
		}
	}

	private void SetFlagNode(string path, bool value)
	{
		if (value)
		{
			CreateNode(path);
		}
		else
		{
			DeleteAllNode(path);
		}
	}
}
