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
	#region IsValidCellAddress
	public static bool IsValidAddress(string address)
	{
		if (string.IsNullOrEmpty(address.Trim()))
		{
			return false;
		}

		address = Utils.ConvertUtil._invariantTextInfo.ToUpper(address);
		var addrs = address.Split(',');
		foreach (var a in addrs)
		{
			StringBuilder r1b = new(), c1b = new(), r2b = new(), c2b = new();
			var isSecond = false;
			for (var i = 0; i < a.Length; i++)
			{
				if (IsCol(a[i]))
				{
					if (isSecond == false)
					{
						if (r1b.Length != 0)
						{
							return false;
						}

						c1b.Append(a[i]);
						if (c1b.Length > 3)
						{
							return false;
						}
					}
					else
					{
						if (r2b.Length != 0)
						{
							return false;
						}

						c2b.Append(a[i]);
						if (c2b.Length > 3)
						{
							return false;
						}
					}
				}
				else if (IsRow(a[i]))
				{
					if (isSecond == false)
					{
						r1b.Append(a[i]);
						if (r1b.Length > 7)
						{
							return false;
						}
					}
					else
					{
						r2b.Append(a[i]);
						if (r2b.Length > 7)
						{
							return false;
						}
					}
				}
				else if (a[i] == ':')
				{
					if (isSecond || i == a.Length - 1)
					{
						return false;
					}

					isSecond = true;
				}
				else if (a[i] == '$')
				{
					if (i == a.Length - 1 || a[i + 1] == ':' ||
						(i > 1 && IsCol(a[i - 1]) && IsCol(a[i + 1])) ||
						(i > 1 && IsRow(a[i - 1]) && IsRow(a[i + 1])))
					{
						return false;
					}
				}
				else
				{
					return false;
				}
			}

			string r1 = r1b.ToString(), c1 = c1b.ToString(), r2 = r2b.ToString(), c2 = c2b.ToString();
			bool ret;
			if (r1 != "" && c1 != "" && r2 == "" && c2 == "")   //Single Cell
			{
				var column = GetColumn(c1);
				var row = int.Parse(r1);
				ret = column >= 1 && column <= ExcelPackage.MaxColumns && row >= 1 && row <= ExcelPackage.MaxRows;
			}
			else if (r1 != "" && r2 != "" && c1 != "" && c2 != "") //Range
			{
				var iR1 = int.Parse(r1);
				var iC1 = GetColumn(c1);
				var iR2 = int.Parse(r2);
				var iC2 = GetColumn(c2);

				ret = iC1 <= iC2 && iR1 <= iR2 &&
					iC1 >= 1 && iC2 <= ExcelPackage.MaxColumns &&
					iR1 >= 1 && iR2 <= ExcelPackage.MaxRows;
			}
			else if (r1 == "" && r2 == "" && c1 != "" && c2 != "") //Full Column
			{
				var iC1 = GetColumn(c1);
				var iC2 = GetColumn(c2);
				ret = iC1 <= iC2 &&
					iC1 >= 1 && iC2 <= ExcelPackage.MaxColumns;
			}
			else if (r1 != "" && r2 != "" && c1 == "" && c2 == "")
			{
				var iR1 = int.Parse(r2);
				var iR2 = int.Parse(r2);

				ret = int.Parse(r1) <= iR2 &&
					iR1 >= 1 &&
					iR2 <= ExcelPackage.MaxRows;
			}
			else
			{
				return false;
			}

			if (ret == false)
			{
				return false;
			}
		}

		return true;
	}

	private static bool IsCol(char c) => c is >= 'A' and <= 'Z';
	private static bool IsRow(char r) => r is >= '0' and <= '9';

	/// <summary>
	/// Checks that a cell address (e.g. A5) is valid.
	/// </summary>
	/// <param name="cellAddress">The alphanumeric cell address</param>
	/// <returns>True if the cell address is valid</returns>
	public static bool IsValidCellAddress(string cellAddress)
	{
		var result = false;
		try
		{
			if (GetRowColFromAddress(cellAddress, out var row, out var col))
			{
				if (row > 0 && col > 0 && row <= ExcelPackage.MaxRows && col <= ExcelPackage.MaxColumns)
				{
					result = true;
				}
				else
				{
					result = false;
				}
			}
		}
		catch
		{
			// An unparsable address is reported as invalid
		}

		return result;
	}
	#endregion
}
