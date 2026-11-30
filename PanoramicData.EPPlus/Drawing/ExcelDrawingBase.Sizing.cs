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
 * Jan Källman		Initial Release		        2010-06-01
 * Jan Källman		License changed GPL-->LGPL 2011-12-16
 *******************************************************************************/
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils;
using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml;

namespace OfficeOpenXml.Drawing;

public partial class ExcelDrawing
{
	private bool _doNotAdjust;
	#region "Internal sizing functions"
	internal int GetPixelLeft()
	{
		var ws = _drawings.Worksheet;
		var mdw = ws.Workbook.MaxFontWidth;

		var pix = 0;
		for (var col = 0; col < From.Column; col++)
		{
			pix += (int)decimal.Truncate(((256 * GetColumnWidth(col + 1) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw);
		}

		pix += From.ColumnOff / EMU_PER_PIXEL;
		return pix;
	}
	internal int GetPixelTop()
	{
		var pix = 0;
		for (var row = 0; row < From.Row; row++)
		{
			pix += (int)(GetRowHeight(row + 1) / 0.75);
		}

		pix += From.RowOff / EMU_PER_PIXEL;
		return pix;
	}
	internal int GetPixelWidth()
	{
		var ws = _drawings.Worksheet;
		var mdw = ws.Workbook.MaxFontWidth;

		var pix = -From.ColumnOff / EMU_PER_PIXEL;
		for (var col = From.Column + 1; col <= To.Column; col++)
		{
			pix += (int)decimal.Truncate(((256 * GetColumnWidth(col) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw);
		}

		pix += Convert.ToInt32(Math.Round(Convert.ToDouble(To.ColumnOff) / EMU_PER_PIXEL, 0));
		return pix;
	}
	internal int GetPixelHeight()
	{
		var ws = _drawings.Worksheet;

		var pix = -(From.RowOff / EMU_PER_PIXEL);
		for (var row = From.Row + 1; row <= To.Row; row++)
		{
			pix += (int)(GetRowHeight(row) / 0.75);
		}

		pix += Convert.ToInt32(Math.Round(Convert.ToDouble(To.RowOff) / EMU_PER_PIXEL, 0));
		return pix;
	}

	private decimal GetColumnWidth(int col)
	{
		var ws = _drawings.Worksheet;
		return ws.GetValueInner(0, col) is not ExcelColumn ? LegacyDecimal.FromDouble(ws.DefaultColWidth) : LegacyDecimal.FromDouble(ws.Column(col).VisualWidth);
	}
	private double GetRowHeight(int row)
	{
		var ws = _drawings.Worksheet;
		object o = null;
		if (ws.ExistsValueInner(row, 0, ref o) && o != null)   //Check that the row exists
		{
			var internalRow = (RowInternal)o;
			return internalRow.Height >= 0 && internalRow.CustomHeight ? internalRow.Height : GetRowHeightFromCellFonts(row, ws);
		}
		else
		{
			//The row exists, check largest font in row

			/**** Default row height is assumed here. Excel calcualtes the row height from the larges font on the line. The formula to this calculation is undocumented, so currently its implemented with constants... ****/
			return GetRowHeightFromCellFonts(row, ws);
		}
	}

	private double GetRowHeightFromCellFonts(int row, ExcelWorksheet ws)
	{
		var dh = ws.DefaultRowHeight;
		if (double.IsNaN(dh) || ws.CustomHeight == false)
		{
			var height = dh;

			var cse = new CellsStoreEnumerator<ExcelCoreValue>(_drawings.Worksheet._values, row, 0, row, ExcelPackage.MaxColumns);
			var styles = _drawings.Worksheet.Workbook.Styles;
			while (cse.Next())
			{
				var xfs = styles.CellXfs[cse.Value._styleId];
				var f = styles.Fonts[xfs.FontId];
				var rh = ExcelFontXml.GetFontHeight(f.Name, f.Size) * 0.75;
				if (rh > height)
				{
					height = rh;
				}
			}

			return height;
		}
		else
		{
			return dh;
		}
	}

	internal void SetPixelTop(int pixels)
	{
		_doNotAdjust = true;
		// The getter refreshes the workbook's cached font width
		_ = _drawings.Worksheet.Workbook.MaxFontWidth;
		var prevPix = 0;
		var pix = (int)(GetRowHeight(1) / 0.75);
		var row = 2;
		while (pix < pixels)
		{
			prevPix = pix;
			pix += (int)(GetRowHeight(row++) / 0.75);
		}

		if (pix == pixels)
		{
			From.Row = row - 1;
			From.RowOff = 0;
		}
		else
		{
			From.Row = row - 2;
			From.RowOff = (pixels - prevPix) * EMU_PER_PIXEL;
		}

		_top = pixels;
		_doNotAdjust = false;
	}
	internal void SetPixelLeft(int pixels)
	{
		_doNotAdjust = true;
		var ws = _drawings.Worksheet;
		var mdw = ws.Workbook.MaxFontWidth;
		var prevPix = 0;
		var pix = (int)decimal.Truncate(((256 * GetColumnWidth(1) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw);
		var col = 2;

		while (pix < pixels)
		{
			prevPix = pix;
			pix += (int)decimal.Truncate(((256 * GetColumnWidth(col++) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw);
		}

		if (pix == pixels)
		{
			From.Column = col - 1;
			From.ColumnOff = 0;
		}
		else
		{
			From.Column = col - 2;
			From.ColumnOff = (pixels - prevPix) * EMU_PER_PIXEL;
		}

		_left = pixels;
		_doNotAdjust = false;
	}
	internal void SetPixelHeight(int pixels) => SetPixelHeight(pixels, STANDARD_DPI);
	internal void SetPixelHeight(int pixels, float dpi)
	{
		_doNotAdjust = true;
		pixels = (int)(pixels / (dpi / STANDARD_DPI) + .5);
		var pixOff = pixels - ((int)(GetRowHeight(From.Row + 1) / 0.75) - From.RowOff / EMU_PER_PIXEL);
		var prevPixOff = pixels;
		var row = From.Row + 1;

		while (pixOff >= 0)
		{
			prevPixOff = pixOff;
			pixOff -= (int)(GetRowHeight(++row) / 0.75);
		}

		To.Row = row - 1;
		if (From.Row == To.Row)
		{
			To.RowOff = From.RowOff + (pixels) * EMU_PER_PIXEL;
		}
		else
		{
			To.RowOff = prevPixOff * EMU_PER_PIXEL;
		}

		_doNotAdjust = false;
	}
	internal void SetPixelWidth(int pixels) => SetPixelWidth(pixels, STANDARD_DPI);
	internal void SetPixelWidth(int pixels, float dpi)
	{
		_doNotAdjust = true;
		var ws = _drawings.Worksheet;
		var mdw = ws.Workbook.MaxFontWidth;

		pixels = (int)(pixels / (dpi / STANDARD_DPI) + .5);
		var pixOff = pixels - ((int)decimal.Truncate(((256 * GetColumnWidth(From.Column + 1) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw) - From.ColumnOff / EMU_PER_PIXEL);
		var prevPixOff = From.ColumnOff / EMU_PER_PIXEL + pixels;
		var col = From.Column + 2;

		while (pixOff >= 0)
		{
			prevPixOff = pixOff;
			pixOff -= (int)decimal.Truncate(((256 * GetColumnWidth(col++) + decimal.Truncate(128 / (decimal)mdw)) / 256) * mdw);
		}

		To.Column = col - 2;
		To.ColumnOff = prevPixOff * EMU_PER_PIXEL;
		_doNotAdjust = false;
	}
	#endregion
}
