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

/// <summary>
/// Base class containing cell address manipulating methods.
/// </summary>
public abstract partial class ExcelCellBase
{
	#region "public functions"
	/// <summary>
	/// Get the sheet, row and column from the CellID
	/// </summary>
	/// <param name="cellID"></param>
	/// <param name="sheet"></param>
	/// <param name="row"></param>
	/// <param name="col"></param>
	static internal void SplitCellID(ulong cellID, out int sheet, out int row, out int col)
	{
		sheet = (int)(cellID % 0x8000);
		col = ((int)(cellID >> 15) & 0x3FF);
		row = ((int)(cellID >> 29));
	}
	/// <summary>
	/// Get the cellID for the cell. 
	/// </summary>
	/// <param name="SheetID"></param>
	/// <param name="row"></param>
	/// <param name="col"></param>
	/// <returns></returns>
	internal static ulong GetCellID(int SheetID, int row, int col) => ((ulong)SheetID) + (((ulong)col) << 15) + (((ulong)row) << 29);
	#endregion
	#region "Formula Functions"
	#region "Address Functions"
	#region GetColumnLetter
	/// <summary>
	/// Returns the character representation of the numbered column
	/// </summary>
	/// <param name="iColumnNumber">The number of the column</param>
	/// <returns>The letter representing the column</returns>
	protected internal static string GetColumnLetter(int iColumnNumber) => GetColumnLetter(iColumnNumber, false);
	protected internal static string GetColumnLetter(int iColumnNumber, bool fixedCol)
	{

		if (iColumnNumber < 1)
		{
			return "#REF!";
		}

		var sCol = new StringBuilder();
		do
		{
			sCol.Insert(0, (char)('A' + ((iColumnNumber - 1) % 26)));
			iColumnNumber = (iColumnNumber - ((iColumnNumber - 1) % 26)) / 26;
		}
		while (iColumnNumber > 0);
		return fixedCol ? "$" + sCol : sCol.ToString();
	}
	#endregion

	internal static bool GetRowColFromAddress(string CellAddress, out int FromRow, out int FromColumn, out int ToRow, out int ToColumn) => GetRowColFromAddress(CellAddress, out FromRow, out FromColumn, out ToRow, out ToColumn, out var fixedFromRow, out var fixedFromColumn, out var fixedToRow, out var fixedToColumn);
	/// <summary>
	/// Get the row/columns for a Cell-address
	/// </summary>
	/// <param name="CellAddress">The address</param>
	/// <param name="FromRow">Returns the to column</param>
	/// <param name="FromColumn">Returns the from column</param>
	/// <param name="ToRow">Returns the to row</param>
	/// <param name="ToColumn">Returns the from row</param>
	/// <param name="fixedFromRow">Is the from row fixed?</param>
	/// <param name="fixedFromColumn">Is the from column fixed?</param>
	/// <param name="fixedToRow">Is the to row fixed?</param>
	/// <param name="fixedToColumn">Is the to column fixed?</param>
	/// <returns></returns>
	[SuppressMessage("Minor Bug", "S2692:IndexOf checks should not be for positive numbers", Justification = "Upstream EPPlus behaviour: a bracket or space at index 0 is deliberately not treated as a separator.")]
	internal static bool GetRowColFromAddress(string CellAddress, out int FromRow, out int FromColumn, out int ToRow, out int ToColumn, out bool fixedFromRow, out bool fixedFromColumn, out bool fixedToRow, out bool fixedToColumn)
	{
		bool ret;
		if (CellAddress.IndexOf('[') > 0) //External reference or reference to Table or Pivottable.
		{
			FromRow = -1;
			FromColumn = -1;
			ToRow = -1;
			ToColumn = -1;
			fixedFromRow = false;
			fixedFromColumn = false;
			fixedToRow = false;
			fixedToColumn = false;
			return false;
		}

		CellAddress = Utils.ConvertUtil._invariantTextInfo.ToUpper(CellAddress);
		//This one can be removed when the worksheet Select format is fixed
		if (CellAddress.IndexOf(' ') > 0)
		{
			CellAddress = CellAddress[..CellAddress.IndexOf(' ')];
		}

		if (CellAddress.IndexOf(':') < 0)
		{
			ret = GetRowColFromAddress(CellAddress, out FromRow, out FromColumn, out fixedFromRow, out fixedFromColumn);
			ToColumn = FromColumn;
			ToRow = FromRow;
			fixedToRow = fixedFromRow;
			fixedToColumn = fixedFromColumn;
		}
		else
		{
			var cells = CellAddress.Split(':');
			ret = GetRowColFromAddress(cells[0], out FromRow, out FromColumn, out fixedFromRow, out fixedFromColumn);
			if (ret)
			{
				ret = GetRowColFromAddress(cells[1], out ToRow, out ToColumn, out fixedToRow, out fixedToColumn);
			}
			else
			{
				GetRowColFromAddress(cells[1], out ToRow, out ToColumn, out fixedToRow, out fixedToColumn);
			}

			if (FromColumn <= 0)
			{
				FromColumn = 1;
			}

			if (FromRow <= 0)
			{
				FromRow = 1;
			}

			if (ToColumn <= 0)
			{
				ToColumn = ExcelPackage.MaxColumns;
			}

			if (ToRow <= 0)
			{
				ToRow = ExcelPackage.MaxRows;
			}
		}

		return ret;
	}
	/// <summary>
	/// Get the row/column for n Cell-address
	/// </summary>
	/// <param name="CellAddress">The address</param>
	/// <param name="Row">Returns Tthe row</param>
	/// <param name="Column">Returns the column</param>
	/// <returns>true if valid</returns>
	internal static bool GetRowColFromAddress(string CellAddress, out int Row, out int Column) => GetRowCol(CellAddress, out Row, out Column, true);
	internal static bool GetRowColFromAddress(string CellAddress, out int row, out int col, out bool fixedRow, out bool fixedCol) => GetRowCol(CellAddress, out row, out col, true, out fixedRow, out fixedCol);
	internal static bool IsAlpha(char c) => c is >= 'A' and <= 'Z';
	/// <summary>
	/// Get the row/column for a Cell-address
	/// </summary>
	/// <param name="address">the address</param>
	/// <param name="row">returns the row</param>
	/// <param name="col">returns the column</param>
	/// <param name="throwException">throw exception if invalid, otherwise returns false</param>
	/// <returns></returns>
	internal static bool GetRowCol(string address, out int row, out int col, bool throwException) => GetRowCol(address, out row, out col, throwException, out var fixedRow, out var fixedCol);
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	internal static bool GetRowCol(string address, out int row, out int col, bool throwException, out bool fixedRow, out bool fixedCol)
	{
		var colPart = true;
		var colStartIx = 0;
		var colLength = 0;
		col = 0;
		row = 0;
		fixedRow = false;
		fixedCol = false;

		if (Utils.ConvertUtil._invariantCompareInfo.IsSuffix(address, "#REF!"))
		{
			row = 0;
			col = 0;
			return true;
		}

		var sheetMarkerIndex = address.IndexOf('!');
		if (sheetMarkerIndex >= 0)
		{
			colStartIx = sheetMarkerIndex + 1;
		}

		address = Utils.ConvertUtil._invariantTextInfo.ToUpper(address);
		for (var i = colStartIx; i < address.Length; i++)
		{
			var c = address[i];
			if (colPart && (c >= 'A' && c <= 'Z') && colLength <= 3)
			{
				col *= 26;
				col += (int)c - 64;
				colLength++;
			}
			else if (c is >= '0' and <= '9')
			{
				row *= 10;
				row += (int)c - 48;
				colPart = false;
			}
			else if (c == '$')
			{
				if (IsAlpha(address[i + 1]))
				{
					colStartIx++;
					fixedCol = true;
				}
				else
				{
					colPart = false;
					fixedRow = true;
				}
			}
			else
			{
				row = 0;
				col = 0;
				return throwException ? throw new Exception(string.Format("Invalid Address format {0}", address)) : false;
			}
		}

		return row != 0 || col != 0;
	}

	private static int GetColumn(string sCol)
	{
		var col = 0;
		var len = sCol.Length - 1;
		for (var i = len; i >= 0; i--)
		{
			col += ((int)sCol[i] - 64) * (int)Math.Pow(26, len - i);
		}

		return col;
	}
	#endregion
	#endregion
}
