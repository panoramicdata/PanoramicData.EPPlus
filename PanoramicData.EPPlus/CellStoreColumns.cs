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
 * Jan Källman		    Added       		        2012-11-25
 *******************************************************************************/
using OfficeOpenXml;
using System.Diagnostics.CodeAnalysis;

/// <summary>
/// The column index of the cell store. It does not depend on the type of the stored values,
/// so the column, page and cell-position logic lives here and <see cref="CellStore{T}"/> only adds the value list.
/// </summary>
internal abstract partial class CellStoreColumns
{
	/**** Size constants ****/
	internal const int pageBits = 10;   //13bits=8192  Note: Maximum is 13 bits since short is used (PageMax=16K)
	internal const int PageSize = 1 << pageBits;
	internal const int PageSizeMin = 1 << 10;
	internal const int PageSizeMax = PageSize << 1; //Double page size
	internal const int ColSizeMin = 32;
	internal const int PagesPerColumnMin = 32;

	internal ColumnIndex[]? _columnIndex;
	internal IndexBase _searchIx = new();
	internal IndexItem _searchItem = new();
	internal int ColumnCount;

	protected int _colPos = -1, _row;

	public void Reset()
	{
		_colPos = -1;
		_row = 0;
	}

	protected CellStoreColumns()
	{
		_columnIndex = new ColumnIndex[ColSizeMin];
	}

	[SuppressMessage("Code Smell", "S2330:Array covariance should not be used", Justification = "BinarySearch only reads the array, so the covariant view as IndexBase[] cannot cause an ArrayTypeMismatchException.")]
	internal int GetPosition(int Column)
	{
		if (Column < ColumnCount && _columnIndex[Column].Index == Column)      //Check if th column is lesser than
		{
			return Column;
		}
		else
		{
			_searchIx.Index = (short)Column;
			return Array.BinarySearch(_columnIndex, 0, ColumnCount, _searchIx);
		}
	}
}
