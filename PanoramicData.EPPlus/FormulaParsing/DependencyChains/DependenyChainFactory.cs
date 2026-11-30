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
 * Jan Källman                      Added                       2012-03-04  
 *******************************************************************************/
using OfficeOpenXml.FormulaParsing.Exceptions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System.Collections.Generic;
using System.Linq;

namespace OfficeOpenXml.FormulaParsing.DependencyChains;

internal static class DependencyChainFactory
{
	internal static DependencyChain Create(ExcelWorkbook wb, ExcelCalculationOption options)
	{
		var depChain = new DependencyChain();
		foreach (var ws in wb.Worksheets)
		{
			if (ws is not ExcelChartsheet)
			{
				GetChain(depChain, wb.FormulaParser.Lexer, ws.Cells, options);
				GetWorksheetNames(ws, depChain, options);
			}
		}

		foreach (var name in wb.Names)
		{
			if (name.NameValue == null)
			{
				GetChain(depChain, wb.FormulaParser.Lexer, name, options);
			}
		}

		return depChain;
	}

	internal static DependencyChain Create(ExcelWorksheet ws, ExcelCalculationOption options)
	{
		ws.CheckSheetType();
		var depChain = new DependencyChain();

		GetChain(depChain, ws.Workbook.FormulaParser.Lexer, ws.Cells, options);

		GetWorksheetNames(ws, depChain, options);

		return depChain;
	}
	internal static DependencyChain Create(ExcelWorksheet ws, string Formula, ExcelCalculationOption options)
	{
		ws.CheckSheetType();
		var depChain = new DependencyChain();

		GetChain(depChain, ws.Workbook.FormulaParser.Lexer, ws, Formula, options);

		return depChain;
	}

	private static void GetWorksheetNames(ExcelWorksheet ws, DependencyChain depChain, ExcelCalculationOption options)
	{
		foreach (var name in ws.Names)
		{
			if (!string.IsNullOrEmpty(name.NameFormula))
			{
				GetChain(depChain, ws.Workbook.FormulaParser.Lexer, name, options);
			}
		}
	}
	internal static DependencyChain Create(ExcelRangeBase range, ExcelCalculationOption options)
	{
		var depChain = new DependencyChain();

		GetChain(depChain, range.Worksheet.Workbook.FormulaParser.Lexer, range, options);

		return depChain;
	}
	private static void GetChain(DependencyChain depChain, ILexer lexer, ExcelNamedRange name, ExcelCalculationOption options)
	{
		var ws = name.Worksheet;
		var id = ExcelCellBase.GetCellID(ws == null ? 0 : ws.SheetID, name.Index, 0);
		if (!depChain.index.ContainsKey(id))
		{
			var f = new FormulaCell { SheetID = ws == null ? 0 : ws.SheetID, Row = name.Index, Column = 0, Formula = name.NameFormula };
			if (!string.IsNullOrEmpty(f.Formula))
			{
				f.Tokens = lexer.Tokenize(f.Formula, ws?.Name).ToList();
				if (ws == null)
				{
					name._workbook._formulaTokens.SetValue(name.Index, 0, f.Tokens);
				}
				else
				{
					ws._formulaTokens.SetValue(name.Index, 0, f.Tokens);
				}

				depChain.Add(f);
				FollowChain(depChain, lexer, name._workbook, ws, f, options);
			}
		}
	}
	private static void GetChain(DependencyChain depChain, ILexer lexer, ExcelWorksheet ws, string formula, ExcelCalculationOption options)
	{
		var f = new FormulaCell
		{
			SheetID = ws.SheetID,
			Row = -1,
			Column = -1,
			Formula = formula
		};
		if (!string.IsNullOrEmpty(f.Formula))
		{
			f.Tokens = lexer.Tokenize(f.Formula, ws.Name).ToList();
			depChain.Add(f);
			FollowChain(depChain, lexer, ws.Workbook, ws, f, options);
		}
	}

	private static void GetChain(DependencyChain depChain, ILexer lexer, ExcelRangeBase Range, ExcelCalculationOption options)
	{
		var ws = Range.Worksheet;
		var fs = new CellsStoreEnumerator<object>(ws._formulas, Range.Start.Row, Range.Start.Column, Range.End.Row, Range.End.Column);
		while (fs.Next())
		{
			if (fs.Value == null || fs.Value.ToString().Trim() == "")
			{
				continue;
			}

			var id = ExcelCellBase.GetCellID(ws.SheetID, fs.Row, fs.Column);
			if (!depChain.index.ContainsKey(id))
			{
				var f = new FormulaCell { SheetID = ws.SheetID, Row = fs.Row, Column = fs.Column };
				f.Formula = GetCellFormula(ws, fs.Value, fs.Row, fs.Column, ws.Name);

				if (!string.IsNullOrEmpty(f.Formula))
				{
					f.Tokens = lexer.Tokenize(f.Formula, Range.Worksheet.Name).ToList();
					ws._formulaTokens.SetValue(fs.Row, fs.Column, f.Tokens);
					depChain.Add(f);
					FollowChain(depChain, lexer, ws.Workbook, ws, f, options);
				}
			}
		}
	}
	/// <summary>
	/// This method follows the calculation chain to get the order of the calculation
	/// The walk is iterative, with an explicit stack, to prevent stackoverflow on extremely large dependency trees (that is, many recursive formulas).
	/// </summary>
	/// <param name="depChain">The dependency chain object</param>
	/// <param name="lexer">The formula tokenizer</param>
	/// <param name="wb">The workbook where the formula comes from</param>
	/// <param name="ws">The worksheet where the formula comes from</param>
	/// <param name="f">The cell function object</param>
	/// <param name="options">Calculation options</param>
	private static void FollowChain(DependencyChain depChain, ILexer lexer, ExcelWorkbook wb, ExcelWorksheet ws, FormulaCell f, ExcelCalculationOption options)
	{
		Stack<FormulaCell> stack = new();
		var step = ChainStep.IterateTokens;
		while (step != ChainStep.Done)
		{
			step = step == ChainStep.IterateTokens
				? FollowTokens(depChain, lexer, wb, ws, ref f, stack, options)
				: FollowCells(depChain, lexer, ws, ref f, stack, options);
		}
	}

	// The walk is a loop over two steps rather than recursion, to avoid stack overflow on extremely large dependency trees.
	private enum ChainStep
	{
		IterateTokens,
		IterateCells,
		Done,
	}

	private static ChainStep FollowTokens(DependencyChain depChain, ILexer lexer, ExcelWorkbook wb, ExcelWorksheet ws, ref FormulaCell f, Stack<FormulaCell> stack, ExcelCalculationOption options)
	{
		while (f.tokenIx < f.Tokens.Count)
		{
			var next = HandleToken(depChain, lexer, wb, ws, ref f, stack, f.Tokens[f.tokenIx], options);
			if (next.HasValue)
			{
				return next.Value;
			}

			f.tokenIx++;
		}

		depChain.CalcOrder.Add(f.Index);
		if (stack.Count > 0)
		{
			f = stack.Pop();
			return ChainStep.IterateCells;
		}

		return ChainStep.Done;
	}

	private static ChainStep? HandleToken(DependencyChain depChain, ILexer lexer, ExcelWorkbook wb, ExcelWorksheet ws, ref FormulaCell f, Stack<FormulaCell> stack, Token t, ExcelCalculationOption options)
	{
		if (t.TokenType == TokenType.ExcelAddress)
		{
			return TryStartAddressIteration(wb, ws, f, t, options) ? ChainStep.IterateCells : null;
		}

		return t.TokenType == TokenType.NameValue ? HandleNameToken(depChain, lexer, wb, ref f, stack, t, options) : null;
	}

	private static ChainStep? HandleNameToken(DependencyChain depChain, ILexer lexer, ExcelWorkbook wb, ref FormulaCell f, Stack<FormulaCell> stack, Token t, ExcelCalculationOption options)
	{
		var name = ResolveName(wb, f, t);
		if (name == null)
		{
			return null;
		}

		if (string.IsNullOrEmpty(name.NameFormula))
		{
			if (name.NameValue != null)
			{
				return null;
			}

			f.iterator = new CellsStoreEnumerator<object>(f.ws._formulas, name.Start.Row,
				name.Start.Column, name.End.Row, name.End.Column);
			return ChainStep.IterateCells;
		}

		var id = ExcelCellBase.GetCellID(name.LocalSheetId, name.Index, 0);
		if (depChain.index.ContainsKey(id))
		{
			ThrowIfCircularNameReference(stack, id, name, options);
			return null;
		}

		var rf = CreateNameFormulaCell(lexer, wb, name);
		depChain.Add(rf);
		stack.Push(f);
		f = rf;
		return ChainStep.IterateTokens;
	}

	private static ChainStep FollowCells(DependencyChain depChain, ILexer lexer, ExcelWorksheet ws, ref FormulaCell f, Stack<FormulaCell> stack, ExcelCalculationOption options)
	{
		while (f.iterator != null && f.iterator.Next())
		{
			var v = f.iterator.Value;
			if (v == null || v.ToString().Trim() == "")
			{
				continue;
			}

			var id = ExcelCellBase.GetCellID(f.ws.SheetID, f.iterator.Row, f.iterator.Column);
			if (!depChain.index.ContainsKey(id))
			{
				var rf = CreateCellFormulaCell(lexer, ws, f, v);
				depChain.Add(rf);
				stack.Push(f);
				f = rf;
				return ChainStep.IterateTokens;
			}

			var circularParent = FindCircularCellReference(stack, id);
			if (circularParent != null)
			{
				ThrowIfCircularReferencesNotAllowed(circularParent, f, options);
				f = stack.Pop();
				return ChainStep.IterateCells;
			}
		}

		f.tokenIx++;
		return ChainStep.IterateTokens;
	}

	private static void ThrowIfCircularReferencesNotAllowed(FormulaCell circularParent, FormulaCell f, ExcelCalculationOption options)
	{
		if (!options.AllowCirculareReferences)
		{
			throw new CircularReferenceException(string.Format("Circular Reference in cell {0}!{1}", circularParent.ws.Name, ExcelCellBase.GetAddress(f.Row, f.Column)));
		}
	}

	private static string GetCellFormula(ExcelWorksheet formulaSheet, object value, int row, int column, string worksheetName) =>
		value is int sharedFormulaIndex
			? formulaSheet._sharedFormulas[sharedFormulaIndex].GetFormula(row, column, worksheetName)
			: value.ToString();

	private static bool TryStartAddressIteration(ExcelWorkbook wb, ExcelWorksheet ws, FormulaCell f, Token t, ExcelCalculationOption options)
	{
		var adr = new ExcelFormulaAddress(t.Value);
		if (adr.Table != null)
		{
			adr.SetRCFromTable(ws._package, new ExcelAddressBase(f.Row, f.Column, f.Row, f.Column));
		}

		if (adr.WorkSheet == null && adr.Collide(new ExcelAddressBase(f.Row, f.Column, f.Row, f.Column)) != ExcelAddressBase.eAddressCollition.No && !options.AllowCirculareReferences)
		{
			throw new CircularReferenceException(string.Format("Circular Reference in cell {0}", ExcelCellBase.GetAddress(f.Row, f.Column)));
		}

		if (adr._fromRow > 0 && adr._fromCol > 0)
		{
			SetAddressWorksheet(wb, ws, f, adr);
			if (f.ws != null)
			{
				f.iterator = new CellsStoreEnumerator<object>(f.ws._formulas, adr.Start.Row, adr.Start.Column, adr.End.Row, adr.End.Column);
				return true;
			}
		}

		return false;
	}

	private static void SetAddressWorksheet(ExcelWorkbook wb, ExcelWorksheet ws, FormulaCell f, ExcelFormulaAddress adr)
	{
		if (!string.IsNullOrEmpty(adr.WorkSheet))
		{
			f.ws = wb.Worksheets[adr.WorkSheet];
		}
		else if (f.ws == null)
		{
			f.ws = ws;
		}
		else if (f.ws.SheetID != f.SheetID)
		{
			f.ws = wb.Worksheets.GetBySheetID(f.SheetID);
		}
	}

	private static ExcelNamedRange ResolveName(ExcelWorkbook wb, FormulaCell f, Token t)
	{
		ExcelAddressSplitter.SplitAddress(t.Value, out _, out var adrWs, out var adrName, f.ws == null ? "" : f.ws.Name);
		if (string.IsNullOrEmpty(adrWs))
		{
			if (!wb.Names.ContainsKey(adrName))
			{
				return null;
			}

			var workbookName = wb.Names[t.Value];
			f.ws = workbookName.Worksheet;
			return workbookName;
		}

		f.ws ??= wb.Worksheets[adrWs];
		ExcelNamedRange name = null;
		if (f.ws.Names.ContainsKey(t.Value))
		{
			name = f.ws.Names[adrName];
		}
		else if (wb.Names.ContainsKey(adrName))
		{
			name = wb.Names[adrName];
		}

		if (name != null)
		{
			f.ws = name.Worksheet;
		}

		return name;
	}

	private static FormulaCell CreateNameFormulaCell(ILexer lexer, ExcelWorkbook wb, ExcelNamedRange name)
	{
		var rf = new FormulaCell
		{
			SheetID = name.LocalSheetId,
			Row = name.Index,
			Column = 0,
			Formula = name.NameFormula
		};
		rf.Tokens = name.LocalSheetId == -1 ? lexer.Tokenize(rf.Formula).ToList() : lexer.Tokenize(rf.Formula, wb.Worksheets.GetBySheetID(name.LocalSheetId).Name).ToList();
		return rf;
	}

	private static void ThrowIfCircularNameReference(Stack<FormulaCell> stack, ulong id, ExcelNamedRange name, ExcelCalculationOption options)
	{
		foreach (var par in stack)
		{
			if (ExcelCellBase.GetCellID(par.SheetID, par.Row, par.Column) == id && !options.AllowCirculareReferences)
			{
				throw new CircularReferenceException(string.Format("Circular Reference in name {0}", name.Name));
			}
		}
	}

	private static FormulaCell CreateCellFormulaCell(ILexer lexer, ExcelWorksheet ws, FormulaCell f, object v)
	{
		var rf = new FormulaCell { SheetID = f.ws.SheetID, Row = f.iterator.Row, Column = f.iterator.Column };
		rf.Formula = GetCellFormula(f.ws, v, f.iterator.Row, f.iterator.Column, ws.Name);
		rf.ws = f.ws;
		rf.Tokens = lexer.Tokenize(rf.Formula, f.ws.Name).ToList();
		ws._formulaTokens.SetValue(rf.Row, rf.Column, rf.Tokens);
		return rf;
	}

	private static FormulaCell FindCircularCellReference(Stack<FormulaCell> stack, ulong id)
	{
		foreach (var par in stack)
		{
			if (ExcelCellBase.GetCellID(par.ws.SheetID, par.iterator.Row, par.iterator.Column) == id)
			{
				return par;
			}
		}

		return null;
	}
}
