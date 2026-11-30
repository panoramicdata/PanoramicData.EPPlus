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
	#region GetAddress
	[SuppressMessage("Major Code Smell", "S2360:Optional parameters should not be used", Justification = "Public API: replacing the optional parameter with overloads would break binary compatibility.")]
	public static string GetAddressRow(int Row, bool Absolute = false) => Absolute ? $"${Row}" : $"{Row}";
	[SuppressMessage("Major Code Smell", "S2360:Optional parameters should not be used", Justification = "Public API: replacing the optional parameter with overloads would break binary compatibility.")]
	public static string GetAddressCol(int Col, bool Absolute = false)
	{
		var colLetter = GetColumnLetter(Col);
		return Absolute ? $"${colLetter}" : $"{colLetter}";
	}
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="Row">The number of the row</param>
	/// <param name="Column">The number of the column in the worksheet</param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int Row, int Column) => GetAddress(Row, Column, false);
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="Row">The number of the row</param>
	/// <param name="Column">The number of the column in the worksheet</param>
	/// <param name="AbsoluteRow">Absolute row</param>
	/// <param name="AbsoluteCol">Absolute column</param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int Row, bool AbsoluteRow, int Column, bool AbsoluteCol) => Row < 1 || Row > ExcelPackage.MaxRows || Column < 1 || Column > ExcelPackage.MaxColumns
			? "#REF!"
			: (AbsoluteCol ? "$" : "") + GetColumnLetter(Column) + (AbsoluteRow ? "$" : "") + Row.ToString();
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="Row">The number of the row</param>
	/// <param name="Column">The number of the column in the worksheet</param>
	/// <param name="Absolute">Get an absolute address ($A$1)</param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int Row, int Column, bool Absolute)
	{
		if (Row == 0 || Column == 0)
		{
			return "#REF!";
		}

		return Absolute ? "$" + GetColumnLetter(Column) + "$" + Row.ToString() : GetColumnLetter(Column) + Row.ToString();
	}
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="FromRow">From row number</param>
	/// <param name="FromColumn">From column number</param>
	/// <param name="ToRow">To row number</param>
	/// <param name="ToColumn">From column number</param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int FromRow, int FromColumn, int ToRow, int ToColumn) => GetAddress(FromRow, FromColumn, ToRow, ToColumn, false);
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="FromRow">From row number</param>
	/// <param name="FromColumn">From column number</param>
	/// <param name="ToRow">To row number</param>
	/// <param name="ToColumn">From column number</param>
	/// <param name="Absolute">if true address is absolute (like $A$1)</param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int FromRow, int FromColumn, int ToRow, int ToColumn, bool Absolute)
	{
		if (FromRow == ToRow && FromColumn == ToColumn)
		{
			return GetAddress(FromRow, FromColumn, Absolute);
		}
		else
		{
			if (FromRow == 1 && ToRow == ExcelPackage.MaxRows)
			{
				var absChar = Absolute ? "$" : "";
				return absChar + GetColumnLetter(FromColumn) + ":" + absChar + GetColumnLetter(ToColumn);
			}
			else if (FromColumn == 1 && ToColumn == ExcelPackage.MaxColumns)
			{
				var absChar = Absolute ? "$" : "";
				return absChar + FromRow.ToString() + ":" + absChar + ToRow.ToString();
			}
			else
			{
				return GetAddress(FromRow, FromColumn, Absolute) + ":" + GetAddress(ToRow, ToColumn, Absolute);
			}
		}
	}
	/// <summary>
	/// Returns the AlphaNumeric representation that Excel expects for a Cell Address
	/// </summary>
	/// <param name="FromRow">From row number</param>
	/// <param name="FromColumn">From column number</param>
	/// <param name="ToRow">To row number</param>
	/// <param name="ToColumn">From column number</param>
	/// <param name="FixedFromColumn"></param>
	/// <param name="FixedFromRow"></param>
	/// <param name="FixedToColumn"></param>
	/// <param name="FixedToRow"></param>
	/// <returns>The cell address in the format A1</returns>
	public static string GetAddress(int FromRow, int FromColumn, int ToRow, int ToColumn, bool FixedFromRow, bool FixedFromColumn, bool FixedToRow, bool FixedToColumn)
	{
		if (FromRow == ToRow && FromColumn == ToColumn)
		{
			return GetAddress(FromRow, FixedFromRow, FromColumn, FixedFromColumn);
		}
		else
		{
			if (FromRow == 1 && ToRow == ExcelPackage.MaxRows)
			{
				return GetColumnLetter(FromColumn, FixedFromColumn) + ":" + GetColumnLetter(ToColumn, FixedToColumn);
			}
			else
			{
				return FromColumn == 1 && ToColumn == ExcelPackage.MaxColumns
					? (FixedFromRow ? "$" : "") + FromRow.ToString() + ":" + (FixedToRow ? "$" : "") + ToRow.ToString()
					: GetAddress(FromRow, FixedFromRow, FromColumn, FixedFromColumn) + ":" + GetAddress(ToRow, FixedToRow, ToColumn, FixedToColumn);
			}
		}
	}
	/// <summary>
	/// Get the full address including the worksheet name
	/// </summary>
	/// <param name="worksheetName">The name of the worksheet</param>
	/// <param name="address">The address</param>
	/// <returns>The full address</returns>
	public static string GetFullAddress(string worksheetName, string address) => GetFullAddress(worksheetName, address, true);
	internal static string GetFullAddress(string worksheetName, string address, bool fullRowCol)
	{
		if (!string.IsNullOrEmpty(worksheetName))
		{
			worksheetName = worksheetName.Replace("'", "''");   //Makesure addresses handle single qoutes
		}

		if (!address.Contains("!", StringComparison.CurrentCulture) || address == "#REF!")
		{
			if (fullRowCol)
			{
				var cells = address.Split(':');
				if (cells.Length > 0)
				{
					address = string.Format("'{0}'!{1}", worksheetName, cells[0]);
					if (cells.Length > 1)
					{
						address += string.Format(":{0}", cells[1]);
					}
				}
			}
			else
			{
				var a = new ExcelAddressBase(address);
				if ((a._fromRow == 1 && a._toRow == ExcelPackage.MaxRows) || (a._fromCol == 1 && a._toCol == ExcelPackage.MaxColumns))
				{
					address = string.Format("'{0}'!{1}{2}:{3}{4}", worksheetName, GetColumnLetter(a._fromCol), a._fromRow, GetColumnLetter(a._toCol), a._toRow);
				}
				else
				{
					address = GetFullAddress(worksheetName, address, true);
				}
			}
		}

		return address;
	}
	#endregion
}
