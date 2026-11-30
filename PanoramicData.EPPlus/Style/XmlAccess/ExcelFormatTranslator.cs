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
using eFormatType = OfficeOpenXml.Style.XmlAccess.ExcelNumberFormatXml.eFormatType;
namespace OfficeOpenXml.Style.XmlAccess;

internal partial class ExcelFormatTranslator
{
	internal enum eSystemDateFormat
	{
		None,
		SystemLongDate,
		SystemLongTime,
		Conditional,
		SystemShortDate,
	}
	internal ExcelFormatTranslator(string format, int numFmtID)
	{
		if (numFmtID == 14)
		{
			NetFormat = NetFormatForWidth = "";
			NetTextFormat = NetTextFormatForWidth = "";
			SpecialDateFormat = eSystemDateFormat.SystemShortDate;
			DataType = eFormatType.DateTime;
		}
		else if (format.Equals("general", StringComparison.OrdinalIgnoreCase))
		{
			NetFormat = NetFormatForWidth = "0.#####";
			NetTextFormat = NetTextFormatForWidth = "";
			DataType = eFormatType.Number;
		}
		else
		{
			ToNetFormat(format, false);
			ToNetFormat(format, true);
		}
	}
	internal string NetTextFormat { get; private set; }
	internal string NetFormat { get; private set; }
	CultureInfo _ci;
	internal CultureInfo Culture
	{
		get
		{
			return _ci == null ? CultureInfo.CurrentCulture : _ci;
		}
		private set
		{
			_ci = value;
		}
	}
	internal eFormatType DataType { get; private set; }
	internal string NetTextFormatForWidth { get; private set; }
	internal string NetFormatForWidth { get; private set; }
	internal string FractionFormat { get; private set; }
	internal eSystemDateFormat SpecialDateFormat { get; private set; }
	// The scan state of ToNetFormat, reset at the start of each pass.
	private int _secCount;
	private bool _isText;
	private bool _isBracket;
	private StringBuilder _bracketText = new();
	private bool _prevBslsh;
	private bool _useMinute;
	private bool _prevUnderScore;
	private bool _ignoreNext;
	private bool _containsAmPm;
	private List<int> _lstDec = [];
	private StringBuilder _sb = new();
	private string _format = "";

	[SuppressMessage("Major Code Smell", "S127:\"for\" loop stop conditions should be invariant", Justification = "A fraction consumes several format characters, so the scan skips past them.")]
	private void ToNetFormat(string excelFormat, bool forColWidth)
	{
		DataType = eFormatType.Unknown;
		_secCount = 0;
		_isText = false;
		_isBracket = false;
		_bracketText = new StringBuilder();
		_prevBslsh = false;
		_useMinute = false;
		_prevUnderScore = false;
		_ignoreNext = false;
		_containsAmPm = excelFormat.Contains("AM/PM");
		_lstDec = [];
		_sb = new StringBuilder();
		_format = "";
		Culture = null;

		if (_containsAmPm)
		{
			excelFormat = Regex.Replace(excelFormat, "AM/PM", "");
			DataType = eFormatType.DateTime;
		}

		for (var pos = 0; pos < excelFormat.Length; pos++)
		{
			pos = ProcessFormatCharacter(excelFormat, pos, forColWidth);
		}

		StoreNetFormat(forColWidth);
	}

	private void StoreNetFormat(bool forColWidth)
	{
		//Add qoutes
		if (DataType == eFormatType.DateTime)
		{
			SetDecimal(_lstDec, _sb); //Remove?
		}

		// AM/PM format
		if (_containsAmPm)
		{
			_format += "tt";
		}

		var text = "";
		if (_format == "")
		{
			_format = _sb.ToString();
		}
		else
		{
			text = _sb.ToString();
		}

		if (forColWidth)
		{
			NetFormatForWidth = _format;
			NetTextFormatForWidth = text;
		}
		else
		{
			NetFormat = _format;
			NetTextFormat = text;
		}

		Culture ??= CultureInfo.CurrentCulture;
	}

	// Handles the character at pos and returns the position of the last character it consumed.
	private int ProcessFormatCharacter(string excelFormat, int pos, bool forColWidth)
	{
		var c = excelFormat[pos];
		if (TryHandleTextState(c))
		{
			return pos;
		}

		if (_prevUnderScore)
		{
			SkipUnderscoreTarget(c, forColWidth);
			return pos;
		}

		if (c == ';') //We use first part (for positive only at this stage)
		{
			ProcessSectionSeparator(c);
			return pos;
		}

		return ProcessFormatToken(excelFormat, pos, c);
	}

	// Quotes, escaped characters, quoted text and bracket text are copied or skipped without being interpreted.
	private bool TryHandleTextState(char c)
	{
		if (c == '"')
		{
			_isText = !_isText;
			return true;
		}

		if (_ignoreNext)
		{
			_ignoreNext = false;
			return true;
		}

		if (_isText && !_isBracket)
		{
			_sb.Append(c);
			return true;
		}

		if (!_isBracket)
		{
			return false;
		}

		AppendBracketCharacter(c);
		return true;
	}

	private void AppendBracketCharacter(char c)
	{
		if (c == ']')
		{
			_isBracket = false;
			ApplyBracketText(_bracketText.ToString(), _sb);
		}
		else
		{
			_bracketText.Append(c);
		}
	}

	private void SkipUnderscoreTarget(char c, bool forColWidth)
	{
		if (forColWidth)
		{
			_sb.AppendFormat("\"{0}\"", c);
		}

		_prevUnderScore = false;
	}

	private void ProcessSectionSeparator(char c)
	{
		_secCount++;
		if (DataType == eFormatType.DateTime || _secCount == 3)
		{
			//Add qoutes
			if (DataType == eFormatType.DateTime)
			{
				SetDecimal(_lstDec, _sb); //Remove?
			}

			_lstDec = [];
			_format = _sb.ToString();
			_sb = new StringBuilder();
		}
		else
		{
			_sb.Append(c);
		}
	}

	private int ProcessFormatToken(string excelFormat, int pos, char c)
	{
		var clc = c.ToString().ToLower(CultureInfo.InvariantCulture)[0];  //Lowercase character
		SetDataType(c, clc);

		if (_prevBslsh)
		{
			if (c is '.' or ',')
			{
				_sb.Append('\\');
			}

			_sb.Append(c);
			_prevBslsh = false;
			return pos;
		}

		if (TryAppendNumberOrTimeToken(c, clc))
		{
			return pos;
		}

		return AppendOtherToken(excelFormat, pos, c);
	}

	//Set the datetype
	private void SetDataType(char c, char clc)
	{
		if (DataType != eFormatType.Unknown)
		{
			return;
		}

		if (IsNumberCharacter(c))
		{
			DataType = eFormatType.Number;
		}
		else if (IsDateCharacter(clc))
		{
			DataType = eFormatType.DateTime;
		}
	}

	private static bool IsNumberCharacter(char c) => c is '0' or '#' or '.';

	private static bool IsDateCharacter(char clc) => clc is 'y' or 'm' or 'd' or 'h' or 's';

	private static bool IsPassThroughCharacter(char c, char clc) => c is '0' or '#' or '.' or ',' or '%' || clc is 'd' or 's';

	private bool TryAppendNumberOrTimeToken(char c, char clc)
	{
		if (c == '[')
		{
			_bracketText.Clear();
			_isBracket = true;
		}
		else if (c == '\\')
		{
			_prevBslsh = true;
		}
		else if (IsPassThroughCharacter(c, clc))
		{
			_sb.Append(c);
			if (c == '.')
			{
				_lstDec.Add(_sb.Length - 1);
			}
		}
		else
		{
			return TryAppendTimeToken(clc);
		}

		return true;
	}

	private bool TryAppendTimeToken(char clc)
	{
		if (clc == 'h')
		{
			_sb.Append(_containsAmPm ? 'h' : 'H');
			_useMinute = true;
			return true;
		}

		if (clc == 'm')
		{
			_sb.Append(_useMinute ? 'm' : 'M');
			return true;
		}

		return false;
	}

	private int AppendOtherToken(string excelFormat, int pos, char c)
	{
		if (c == '_') //Skip next but use for alignment
		{
			_prevUnderScore = true;
		}
		else if (c == '?')
		{
			_sb.Append(' ');
		}
		else if (c == '/')
		{
			return DataType == eFormatType.Number ? AppendFraction(excelFormat, pos, _sb) : AppendSlash(pos);
		}
		else if (c == '*')
		{
			//repeat char--> ignore
			_ignoreNext = true;
		}
		else
		{
			_sb.Append(c == '@' ? "{0}" : c.ToString());
		}

		return pos;
	}

	private int AppendSlash(int pos)
	{
		_sb.Append('/');
		return pos;
	}

	private void ApplyBracketText(string bracketText, StringBuilder sb)
	{
		if (bracketText[0] == '$')  //Local Info
		{
			var li = Regex.Split(bracketText, "-");
			if (li[0].Length > 1)
			{
				sb.Append("\"" + li[0][1..] + "\"");     //Currency symbol
			}

			if (li.Length > 1)
			{
				ApplyLocaleId(li[1]);
			}
		}
		else if (bracketText.StartsWith("<") ||
				bracketText.StartsWith(">") ||
				bracketText.StartsWith("=")) //Conditional
		{
			SpecialDateFormat = eSystemDateFormat.Conditional;
		}
		else
		{
			sb.Append(bracketText);
			SpecialDateFormat = eSystemDateFormat.Conditional;
		}
	}

	private void ApplyLocaleId(string localeId)
	{
		if (localeId.Equals("f800", StringComparison.OrdinalIgnoreCase))
		{
			SpecialDateFormat = eSystemDateFormat.SystemLongDate;
		}
		else if (localeId.Equals("f400", StringComparison.OrdinalIgnoreCase))
		{
			SpecialDateFormat = eSystemDateFormat.SystemLongTime;
		}
		else
		{
			var num = int.Parse(localeId, NumberStyles.HexNumber);
			try
			{
				Culture = CultureInfo.GetCultureInfo(num & 0xFFFF);
			}
			catch
			{
				Culture = null;
			}
		}
	}

	private static void SetDecimal(List<int> lstDec, StringBuilder sb)
	{
		if (lstDec.Count > 1)
		{
			for (var i = lstDec.Count - 1; i >= 0; i--)
			{
				sb.Insert(lstDec[i] + 1, '\'');
				sb.Insert(lstDec[i], '\'');
			}
		}
	}

}
