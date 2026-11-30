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
	#region UpdateFormulaReferences
	/// <summary>
	/// Updates the Excel formula so that all the cellAddresses are incremented by the row and column increments
	/// if they fall after the afterRow and afterColumn.
	/// Supports inserting rows and columns into existing templates.
	/// </summary>
	/// <param name="formula">The Excel formula</param>
	/// <param name="rowIncrement">The amount to increment the cell reference by</param>
	/// <param name="colIncrement">The amount to increment the cell reference by</param>
	/// <param name="afterRow">Only change rows after this row</param>
	/// <param name="afterColumn">Only change columns after this column</param>
	/// <param name="currentSheet">The sheet that contains the formula currently being processed.</param>
	/// <param name="modifiedSheet">The sheet where cells are being inserted or deleted.</param>
	/// <param name="setFixed">Fixed address</param>
	/// <returns>The updated version of the <paramref name="formula"/>.</returns>
	internal static string UpdateFormulaReferences(string formula, int rowIncrement, int colIncrement, int afterRow, int afterColumn, string currentSheet, string modifiedSheet, bool setFixed = false)
	{
		try
		{
			var sct = new SourceCodeTokenizer(FunctionNameProvider.Empty, NameValueProvider.Empty);
			var tokens = sct.Tokenize(formula);
			var f = new StringBuilder();
			foreach (var t in tokens)
			{
				if (t.TokenType == TokenType.ExcelAddress)
				{
					var a = new ExcelAddressBase(t.Value);
					var referencesModifiedWorksheet = (string.IsNullOrEmpty(a._ws) && currentSheet.Equals(modifiedSheet, StringComparison.CurrentCultureIgnoreCase)) || modifiedSheet.Equals(a._ws, StringComparison.CurrentCultureIgnoreCase);

					if (!setFixed && (!string.IsNullOrEmpty(a._wb) || !referencesModifiedWorksheet))
					{
						// This address is in a different worksheet or workbook; no update is required.
						f.Append(a.Address);
						continue;
					}
					// Persist fully-qualified worksheet references.
					if (!string.IsNullOrEmpty(a._ws))
					{
						f.Append($"'{a._ws}'!");
					}

					if (rowIncrement > 0)
					{
						a = a.AddRow(afterRow, rowIncrement, setFixed);
					}
					else if (rowIncrement < 0)
					{
						a = a.DeleteRow(afterRow, -rowIncrement, setFixed);
					}

					if (colIncrement > 0)
					{
						a = a.AddColumn(afterColumn, colIncrement, setFixed);
					}
					else if (colIncrement < 0)
					{
						a = a.DeleteColumn(afterColumn, -colIncrement, setFixed);
					}

					if (a == null || !a.IsValidRowCol())
					{
						f.Append("#REF!");
					}
					else
					{
						// If the address was not shifted, then a.Address will still have the sheet name.
						var address = a.Address.Split('!');
						if (address.Length > 1)
						{
							f.Append(address[1]);
						}
						else
						{
							f.Append(a.Address);
						}
					}
				}
				else
				{
					f.Append(t.Value);
				}
			}

			return f.ToString();
		}
		catch //Invalid formula, skip updating addresses
		{
			return formula;
		}
	}

	/// <summary>
	/// Updates all the references to a renamed sheet in a formula.
	/// </summary>
	/// <param name="formula">The formula to updated.</param>
	/// <param name="oldSheetName">The old sheet name.</param>
	/// <param name="newSheetName">The new sheet name.</param>
	/// <returns>The formula with all cross-sheet references updated.</returns>
	internal static string UpdateFormulaSheetReferences(string formula, string oldSheetName, string newSheetName)
	{
		if (string.IsNullOrEmpty(oldSheetName))
		{
			throw new ArgumentNullException(nameof(oldSheetName));
		}

		if (string.IsNullOrEmpty(newSheetName))
		{
			throw new ArgumentNullException(nameof(newSheetName));
		}

		try
		{
			var sct = new SourceCodeTokenizer(FunctionNameProvider.Empty, NameValueProvider.Empty);
			var tokens = sct.Tokenize(formula);
			var f = new StringBuilder();
			foreach (var t in tokens)
			{
				if (t.TokenType == TokenType.ExcelAddress)
				{
					var a = new ExcelAddressBase(t.Value);
					if (a == null || !a.IsValidRowCol())
					{
						f.Append("#REF!");
					}
					else
					{
						a.ChangeWorksheet(oldSheetName, newSheetName);
						f.Append(a.Address);
					}
				}
				else
				{
					f.Append(t.Value);
				}
			}

			return f.ToString();
		}
		catch //Invalid formula, skip updating addresses
		{
			return formula;
		}
	}
	#endregion
}
