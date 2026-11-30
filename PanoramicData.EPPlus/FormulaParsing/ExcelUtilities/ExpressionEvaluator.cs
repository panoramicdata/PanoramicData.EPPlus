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
 * Mats Alm   		                Added       		        2013-03-01 (Prior file history on https://github.com/swmal/ExcelFormulaParser)
 *******************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Operators;
using OfficeOpenXml.FormulaParsing.ExpressionGraph;
using System;
using System.Text.RegularExpressions;

namespace OfficeOpenXml.FormulaParsing.ExcelUtilities;

public class ExpressionEvaluator
{
	private readonly WildCardValueMatcher _wildCardValueMatcher;
	private readonly CompileResultFactory _compileResultFactory;

	public ExpressionEvaluator()
		: this(new WildCardValueMatcher(), new CompileResultFactory())
	{

	}

	public ExpressionEvaluator(WildCardValueMatcher wildCardValueMatcher, CompileResultFactory compileResultFactory)
	{
		_wildCardValueMatcher = wildCardValueMatcher;
		_compileResultFactory = compileResultFactory;
	}

	private static string GetNonAlphanumericStartChars(string expression)
	{
		if (!string.IsNullOrEmpty(expression))
		{
			if (Regex.IsMatch(expression, @"^([^a-zA-Z0-9]{2})"))
			{
				return expression[..2];
			}

			if (Regex.IsMatch(expression, @"^([^a-zA-Z0-9]{1})"))
			{
				return expression[..1];
			}
		}

		return null;
	}

	private bool EvaluateOperator(object left, object right, IOperator op)
	{
		var leftResult = _compileResultFactory.Create(left);
		var rightResult = _compileResultFactory.Create(right);
		var result = op.Apply(leftResult, rightResult);
		return result.DataType != DataType.Boolean ? throw new ArgumentException("Illegal operator in expression") : (bool)result.Result;
	}

	public static bool TryConvertToDouble(object op, out double d)
	{
		if (op is double or int)
		{
			d = Convert.ToDouble(op);
			return true;
		}
		else if (op is DateTime dateTime)
		{
			d = dateTime.ToOADate();
			return true;
		}
		else if (op != null)
		{
			if (double.TryParse(op.ToString(), out d))
			{
				return true;
			}
		}

		d = 0;
		return false;
	}

	public bool Evaluate(object left, string expression)
	{
		if (expression == string.Empty)
		{
			return left == null;
		}

		var operatorCandidate = GetNonAlphanumericStartChars(expression);
		if (!string.IsNullOrEmpty(operatorCandidate) && operatorCandidate != "-" && OperatorsDict.Instance.TryGetValue(operatorCandidate, out var op))
		{
			return EvaluateWithOperator(left, expression.Replace(operatorCandidate, string.Empty), op);
		}

		return _wildCardValueMatcher.IsMatch(expression, left) == 0;
	}

	private static bool? EvaluateNullOperand(object left, string right, IOperator op)
	{
		if (left == null && right == string.Empty)
		{
			return op.Operator == Operators.Equals;
		}

		if (left == null ^ right == string.Empty)
		{
			return op.Operator == Operators.NotEqualTo;
		}

		return null;
	}

	private bool EvaluateWithOperator(object left, string right, IOperator op)
	{
		var nullOperandResult = EvaluateNullOperand(left, right, op);
		if (nullOperandResult.HasValue)
		{
			return nullOperandResult.Value;
		}

		var leftIsNumeric = TryConvertToDouble(left, out var leftNum);
		var rightIsNumeric = double.TryParse(right, out var rightNum);
		var rightIsDate = DateTime.TryParse(right, out var date);
		if (leftIsNumeric && rightIsNumeric)
		{
			return EvaluateOperator(leftNum, rightNum, op);
		}

		if (leftIsNumeric && rightIsDate)
		{
			return EvaluateOperator(leftNum, date.ToOADate(), op);
		}

		return leftIsNumeric != rightIsNumeric ? op.Operator == Operators.NotEqualTo : EvaluateOperator(left, right, op);
	}
}
