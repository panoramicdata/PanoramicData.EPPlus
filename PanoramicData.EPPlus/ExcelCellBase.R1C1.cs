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
* Jan Källman		Initial Release		        2009-10-01
* Jan Källman		License changed GPL-->LGPL 2011-12-27
*******************************************************************************/
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using System.Text;
namespace OfficeOpenXml;

public abstract partial class ExcelCellBase
{
	private delegate string dlgTransl(string part, int row, int col);
	#region R1C1 Functions"
	/// <summary>
	/// Translates a R1C1 to an absolut address/Formula
	/// </summary>
	/// <param name="value">Address</param>
	/// <param name="row">Current row</param>
	/// <param name="col">Current column</param>
	/// <returns>The RC address</returns>
	public static string TranslateFromR1C1(string value, int row, int col) => Translate(value, ToAbs, row, col);
	/// <summary>
	/// Translates a absolut address to R1C1 Format
	/// </summary>
	/// <param name="value">R1C1 Address</param>
	/// <param name="row">Current row</param>
	/// <param name="col">Current column</param>
	/// <returns>The absolut address/Formula</returns>
	public static string TranslateToR1C1(string value, int row, int col) => Translate(value, ToR1C1, row, col);
	/// <summary>
	/// Translates betweein R1C1 or absolut addresses
	/// </summary>
	/// <param name="value">The addresss/function</param>
	/// <param name="addressTranslator">The translating function</param>
	/// <param name="row"></param>
	/// <param name="col"></param>
	/// <returns></returns>
	private static string Translate(string value, dlgTransl addressTranslator, int row, int col)
	{
		if (value == "")
		{
			return "";
		}

		var lexer = new Lexer(SourceCodeTokenizer.R1C1, new SyntacticAnalyzer());
		var tokens = lexer.Tokenize(value, null);
		foreach (var token in tokens)
		{
			if (token.TokenType == TokenType.ExcelAddress || token.TokenType.Equals(TokenType.NameValue) || token.TokenType == TokenType.ExcelAddressR1C1)
			{
				var part = addressTranslator(token.Value, row, col);
				token.Value = part;
			}

		}

		var ret = string.Join("", tokens.Select(x => x.Value).ToArray());
		return ret;
	}
	/// <summary>
	/// Translate to R1C1
	/// </summary>
	/// <param name="part">the value to be translated</param>
	/// <param name="row"></param>
	/// <param name="col"></param>
	/// <returns></returns>
	private static string ToR1C1(string part, int row, int col)
	{
		var shInd = part.IndexOf('!');
		var sh = "";
		if (shInd > 0)
		{
			sh = part[..(shInd + 1)];
			part = part[(shInd + 1)..];
		}

		var delim = part.IndexOf(':');
		if (delim > 0)
		{
			var p1 = ToR1C1_1(part[..delim], row, col);
			var p2 = ToR1C1_1(part[(delim + 1)..], row, col);
			return p1.Equals(p2) ? p1 : sh + p1 + ":" + p2;
		}

		else
		{
			return sh + ToR1C1_1(part, row, col);
		}
	}
	private static string ToR1C1_1(string part, int row, int col)
	{
		StringBuilder sb = new();
		if (GetRowCol(part, out var addrRow, out var addrCol, false, out var fixRow, out var fixCol))
		{
			if (addrRow == 0 && addrCol == 0)
			{
				return part;
			}

			if (addrRow > 0)
			{
				sb.Append(fixRow ? $"R{addrRow}" : (addrRow == row ? "R" : $"R[{addrRow - row}]"));
			}

			if (addrCol > 0)
			{
				sb.Append(fixCol ? $"C{addrCol}" : (addrCol == col ? "C" : $"C[{addrCol - col}]"));
			}

			return sb.ToString();
		}
		else
		{
			return part;
		}
	}

	/// <summary>
	/// Translates to absolute address
	/// </summary>
	/// <param name="part"></param>
	/// <param name="row"></param>
	/// <param name="col"></param> 
	/// <returns></returns>
	private static string ToAbs(string part, int row, int col)
	{
		var shInd = part.IndexOf('!');
		var sh = "";
		if (shInd > 0)
		{
			sh = part[..(shInd + 1)];
			part = part[(shInd + 1)..];
		}

		var delim = part.IndexOf(':');
		if (delim > 0)
		{
			var p1 = ToAbs_1(part[..delim], row, col, false);
			var p2 = ToAbs_1(part[(delim + 1)..], row, col, false);
			return p1.Equals(p2) ? p1 : sh + p1 + ":" + p2;
		}
		else
		{
			return sh + ToAbs_1(part, row, col, true);
		}
	}
	private static string ToAbs_1(string part, int row, int col, bool isSingle)
	{
		var check = Utils.ConvertUtil._invariantTextInfo.ToUpper(part);
		// Bug
		var rStart = check.IndexOf("R");
		var cStart = check.IndexOf("C");
		if (rStart != 0 && cStart != 0)
		{
			return part;
		}

		if (part.Length == 1) //R or C
		{
			if (rStart == 0)
			{
				return $"{row}:{row}";
			}
			else
			{
				var cLetter = GetColumnLetter(col);
				return $"{cLetter}:{cLetter}";
			}

		}

		bool absoluteRow, absoluteCol;
		if (cStart == -1)
		{
			var RNum = GetRC(part[1..], row, out absoluteRow);
			if (RNum > int.MinValue)
			{
				var r = GetAddressRow(RNum, absoluteRow);
				return isSingle ? $"{r}:{r}" : $"{r}";
			}
			else
			{
				return part;
			}
		}

		if (rStart == -1)
		{
			var CNum = GetRC(part[1..], col, out absoluteCol);
			if (CNum > int.MinValue)
			{
				var c = GetAddressCol(CNum, absoluteCol);
				return isSingle ? $"{c}:{c}" : $"{c}";
			}
			else
			{
				return part;
			}
		}

		{
			int RNum, CNum;
			if (1 == cStart)
			{
				RNum = row;
				absoluteRow = false;
			}
			else
			{
				RNum = GetRC(part[1..cStart], row, out absoluteRow);
			}

			if ((part.Length - 1) == cStart)
			{
				CNum = col;
				absoluteCol = false;
			}
			else
			{
				CNum = GetRC(part.Substring(cStart + 1), col, out absoluteCol);
			}


			return RNum > int.MinValue && CNum > int.MinValue ? GetAddress(RNum, absoluteRow, CNum, absoluteCol) : part;
		}
	}
	/// <summary>
	/// Adds or subtracts a row or column to an address
	/// </summary>
	/// <param name="Address"></param>
	/// <param name="row"></param>
	/// <param name="col"></param>
	/// <param name="rowIncr"></param>
	/// <param name="colIncr"></param>
	/// <returns></returns>
	private static string AddToRowColumnTranslator(string Address, int row, int col, int rowIncr, int colIncr)
	{
		if (Address == "#REF!")
		{
			return Address;
		}

		if (GetRowCol(Address, out var fromRow, out var fromCol, false))
		{
			if (fromRow == 0 || fromCol == 0)
			{
				return Address;
			}

			if (rowIncr != 0 && row != 0 && fromRow >= row && Address.IndexOf('$', 1) == -1)
			{
				if (fromRow < row - rowIncr)
				{
					return "#REF!";
				}

				fromRow = fromRow + rowIncr;
			}

			if (colIncr != 0 && col != 0 && fromCol >= col && Utils.ConvertUtil._invariantCompareInfo.IsPrefix(Address, "$") == false)
			{
				if (fromCol < col - colIncr)
				{
					return "#REF!";
				}

				fromCol = fromCol + colIncr;
			}

			Address = GetAddress(fromRow, Address.IndexOf('$', 1) > -1, fromCol, Utils.ConvertUtil._invariantCompareInfo.IsPrefix(Address, "$"));
		}

		return Address;
	}

	/// <summary>
	/// Returns with brackets if the value is negative
	/// </summary>
	/// <param name="v">The value</param>
	/// <returns></returns>
	private static string GetRCFmt(int v) => (v < 0 ? string.Format("[{0}]", v) : v > 0 ? v.ToString() : "");
	/// <summary>
	/// Get the offset value for RC format
	/// </summary>
	/// <param name="value"></param>
	/// <param name="OffsetValue"></param>
	/// <param name="fixedAddr"></param>
	/// <returns></returns>
	private static int GetRC(string value, int OffsetValue, out bool fixedAddr)
	{
		if (value == "")
		{
			fixedAddr = false;
			return OffsetValue;
		}

		int num;
		if (value[0] == '[' && value[^1] == ']') //Offset?                
		{
			fixedAddr = false;
			return int.TryParse(value[1..^1], NumberStyles.Any, CultureInfo.InvariantCulture, out num) ? OffsetValue + num : int.MinValue;
		}
		else
		{
			fixedAddr = true;
			return int.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out num) ? num : int.MinValue;
		}
	}
	#endregion
}
