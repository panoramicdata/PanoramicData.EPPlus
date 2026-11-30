internal partial class CellStoreColumns
{
	internal bool GetDimension(out int fromRow, out int fromCol, out int toRow, out int toCol)
	{
		fromRow = fromCol = toRow = toCol = 0;
		if (ColumnCount == 0 || !TryGetColumnRange(out var fromIndex, out var firstCol, out var lastCol))
		{
			return false;
		}

		if (!TryGetRowRange(fromIndex, out var firstRow, out var lastRow))
		{
			return false;
		}

		fromRow = firstRow;
		toRow = lastRow;
		fromCol = firstCol;
		toCol = lastCol;
		return true;
	}

	private bool TryGetColumnRange(out int fromIndex, out int fromCol, out int toCol)
	{
		fromCol = _columnIndex[0].Index;
		fromIndex = 0;
		toCol = 0;
		if (fromCol <= 0 && ColumnCount > 1)
		{
			fromCol = _columnIndex[1].Index;
			fromIndex = 1;
		}
		else if (ColumnCount == 1 && fromCol <= 0)
		{
			return false;
		}

		toCol = _columnIndex[GetLastColumnPosition()].Index;
		return toCol != 0;
	}

	private bool TryGetRowRange(int fromIndex, out int fromRow, out int toRow)
	{
		fromRow = toRow = 0;
		for (var c = fromIndex; c < ColumnCount; c++)
		{
			if (_columnIndex[c].PageCount != 0)
			{
				ExtendRowRange(c, ref fromRow, ref toRow);
			}
		}

		return fromRow > 0 && toRow > 0;
	}

	private void ExtendRowRange(int c, ref int fromRow, ref int toRow)
	{
		var first = GetFirstRow(c);
		if (first <= 0)
		{
			return;
		}

		var last = GetLastRow(c, first);
		if (first < fromRow || fromRow == 0)
		{
			fromRow = first;
		}

		if (last > toRow || toRow == 0)
		{
			toRow = last;
		}
	}

	private int GetLastColumnPosition()
	{
		var col = ColumnCount - 1;
		while (col > 0)
		{
			if (_columnIndex[col].PageCount == 0 || _columnIndex[col]._pages[0].RowCount > 1 || _columnIndex[col]._pages[0].Rows[0].Index > 0)
			{
				break;
			}

			col--;
		}

		return col;
	}

	private int GetFirstRow(int c)
	{
		int first;
		if (_columnIndex[c]._pages[0].RowCount > 0 && _columnIndex[c]._pages[0].Rows[0].Index > 0)
		{
			first = _columnIndex[c]._pages[0].IndexOffset + _columnIndex[c]._pages[0].Rows[0].Index;
		}
		else
		{
			if (_columnIndex[c]._pages[0].RowCount > 1)
			{
				first = _columnIndex[c]._pages[0].IndexOffset + _columnIndex[c]._pages[0].Rows[1].Index;
			}
			else if (_columnIndex[c].PageCount > 1)
			{
				first = _columnIndex[c]._pages[0].IndexOffset + _columnIndex[c]._pages[1].Rows[0].Index;
			}
			else
			{
				first = 0;
			}
		}

		return first;
	}

	private int GetLastRow(int c, int first)
	{
		int last;
		var lp = _columnIndex[c].PageCount - 1;
		while (_columnIndex[c]._pages[lp].RowCount == 0 && lp != 0)
		{
			lp--;
		}

		var p = _columnIndex[c]._pages[lp];
		if (p.RowCount > 0)
		{
			last = p.IndexOffset + p.Rows[p.RowCount - 1].Index;
		}
		else
		{
			last = first;
		}

		return last;
	}
}
