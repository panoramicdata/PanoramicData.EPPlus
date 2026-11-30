internal partial class CellStoreColumns
{
	///
	private static int DeleteCells(PageIndex page, int fromRow, int toRow, bool shift)
	{
		var fromPos = ToInsertionPoint(page.GetPosition(fromRow - page.IndexOffset));
		var maxRow = page.MaxIndex;
		var toPos = ToInsertionPoint(page.GetPosition(Math.Min(toRow - page.IndexOffset, PageSizeMax)));
		if (fromPos <= toPos && fromPos < page.RowCount && page.GetIndex(fromPos) < toRow)
		{
			return DeleteCellsInRange(page, fromRow, toRow, shift, fromPos, toPos);
		}

		if (shift)
		{
			UpdateRowIndex(page, toPos, toRow - fromRow);
		}

		return toRow < maxRow ? toRow : maxRow;
	}

	private static int DeleteCellsInRange(PageIndex page, int fromRow, int toRow, bool shift, int fromPos, int toPos)
	{
		if (toRow > page.MaxIndex)
		{
			if (fromRow == page.MinIndex) //Delete entire page, late in the page delete method
			{
				return fromRow;
			}

			var r = page.MaxIndex;
			var deletedRow = page.RowCount - fromPos;
			page.RowCount -= deletedRow;
			return r + 1;
		}

		if (shift)
		{
			UpdateRowIndex(page, toPos, toRow - fromRow);
		}

		Array.Copy(page.Rows, toPos, page.Rows, fromPos, page.RowCount - toPos);
		page.RowCount -= toPos - fromPos;

		return toRow;
	}

	private void DeleteColumns(int fromCol, int columns, bool shift)
	{
		var fPos = ToInsertionPoint(GetPosition(fromCol));
		var tPos = FindDeleteEndPosition(fPos, fromCol + columns);
		if (ColumnCount <= fPos)
		{
			return;
		}

		if (_columnIndex[fPos].Index >= fromCol && _columnIndex[fPos].Index <= fromCol + columns)
		{
			if (tPos < ColumnCount)
			{
				Array.Copy(_columnIndex, tPos, _columnIndex, fPos, ColumnCount - tPos);
			}

			ColumnCount -= tPos - fPos;
		}

		if (shift)
		{
			for (var c = fPos; c < ColumnCount; c++)
			{
				_columnIndex[c].Index -= (short)columns;
			}
		}
	}

	private int FindDeleteEndPosition(int fPos, int firstColumnKept)
	{
		var tPos = fPos;
		for (var c = fPos; c <= ColumnCount; c++)
		{
			tPos = c;
			if (tPos == ColumnCount || _columnIndex[c].Index >= firstColumnKept)
			{
				break;
			}
		}

		return tPos;
	}
}
