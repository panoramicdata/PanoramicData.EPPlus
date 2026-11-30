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
using System.Text;
namespace OfficeOpenXml.Style.XmlAccess;

internal partial class ExcelFormatTranslator
{
	// Returns the index just past the fraction; the caller assigns it to its loop counter.
	private int AppendFraction(string excelFormat, int pos, StringBuilder sb)
	{
		var startPos = pos - 1;
		while (startPos >= 0 && IsFractionStartCharacter(excelFormat[startPos]))
		{
			startPos--;
		}

		if (startPos > 0)  //RemovePart
		{
			sb.Remove(sb.Length - (pos - startPos - 1), (pos - startPos - 1));
		}

		var endPos = pos + 1;
		while (endPos < excelFormat.Length && IsFractionEndCharacter(excelFormat[endPos]))
		{
			endPos++;
		}

		if (FractionFormat != "")
		{
			FractionFormat = excelFormat.Substring(startPos + 1, endPos - startPos - 1);
		}

		sb.Append('?'); //Will be replaced later on by the fraction
		return endPos;
	}

	private static bool IsFractionStartCharacter(char c) => c is '?' or '#' or '0';

	private static bool IsFractionEndCharacter(char c) => c is '?' or '#' or (>= '0' and <= '9');

	[SuppressMessage("Major Bug", "S1244:Floating point numbers should not be tested for equality", Justification = "Zero is formatted specially only when it is exactly zero.")]
	internal string FormatFraction(double d)
	{
		var intPart = (int)d;

		var fmt = FractionFormat.Split('/');

		if (!int.TryParse(fmt[1], out var fixedDenominator))
		{
			fixedDenominator = 0;
		}

		if (d == 0 || double.IsNaN(d))
		{
			return FormatZeroFraction(fmt);
		}

		var sign = d < 0 ? "-" : "";
		var (numerator, denomerator) = GetFractionTerms(d, intPart, fmt[1].Length, fixedDenominator);
		return FormatFractionResult(sign, intPart, numerator, denomerator, fmt);
	}

	private string FormatZeroFraction(string[] fmt) => fmt[0].Trim() == "" && fmt[1].Trim() == ""
		? new string(' ', FractionFormat.Length)
		: 0.ToString(fmt[0]) + "/" + 1.ToString(fmt[0]);

	private static (int Numerator, int Denominator) GetFractionTerms(double d, int intPart, int maxDigits, int fixedDenominator)
	{
		if (fixedDenominator != 0)
		{
			return ((int)Math.Round((d - intPart) / (1D / fixedDenominator), 0), fixedDenominator);
		}

		if (maxDigits is < 1 or > 12)
		{
			throw (new ArgumentException("Number of digits out of range (1-12)"));
		}

		return ApproximateFraction(d, intPart, maxDigits);
	}

	private string FormatFractionResult(string sign, int intPart, int numerator, int denomerator, string[] fmt)
	{
		if (numerator == denomerator || numerator == 0)
		{
			if (numerator == denomerator)
			{
				intPart++;
			}

			return sign + intPart.ToString(NetFormat).Replace("?", new string(' ', FractionFormat.Length));
		}

		return intPart == 0
			? sign + FmtInt(numerator, fmt[0]) + "/" + FmtInt(denomerator, fmt[1])
			: sign + intPart.ToString(NetFormat).Replace("?", FmtInt(numerator, fmt[0]) + "/" + FmtInt(denomerator, fmt[1]));
	}

	// Continued fraction expansion, stopping before either term exceeds maxDigits digits.
	[SuppressMessage("Major Bug", "S1244:Floating point numbers should not be tested for equality", Justification = "Exact equality is the convergence test of the published algorithm; a tolerance would change the fractions produced.")]
	private static (int Numerator, int Denominator) ApproximateFraction(double d, int intPart, int maxDigits)
	{
		List<double> numerators = [1, 0];
		List<double> denominators = [0, 1];

		var maxNum = 0;
		for (var i = 0; i < maxDigits; i++)
		{
			maxNum += 9 * (int)Math.Pow(10, i);
		}

		var divRes = 1 / (Math.Abs(d) - intPart);
		double result, prevResult = double.NaN;
		int listPos = 2, index = 1;
		while (true)
		{
			index++;
			var intDivRes = Math.Floor(divRes);
			numerators.Add((intDivRes * numerators[index - 1] + numerators[index - 2]));
			if (numerators[index] > maxNum)
			{
				break;
			}

			denominators.Add((intDivRes * denominators[index - 1] + denominators[index - 2]));

			result = numerators[index] / denominators[index];
			if (denominators[index] > maxNum)
			{
				break;
			}

			listPos = index;

			if (result == prevResult || result == d)
			{
				break;
			}

			prevResult = result;

			divRes = 1 / (divRes - intDivRes);  //Rest
		}

		return ((int)numerators[listPos], (int)denominators[listPos]);
	}

	private static string FmtInt(double value, string format)
	{
		var v = value.ToString("#");
		var pad = new StringBuilder();
		if (v.Length < format.Length)
		{
			for (var i = format.Length - v.Length - 1; i >= 0; i--)
			{
				if (format[i] == '?')
				{
					pad.Append(' ');
				}
				else if (format[i] == ' ')
				{
					pad.Append('0');
				}
			}
		}

		return pad.Append(v).ToString();
	}
}
