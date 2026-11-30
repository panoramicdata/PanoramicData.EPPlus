using OfficeOpenXml;
using System.Diagnostics.CodeAnalysis;

internal partial class CellStoreColumns
{
	private bool GetPrevCellInColumn(ref int row, ref int col, int c, int minRow, int minColPos, int maxColPos)
	{
		var ret = GetPrevCell(ref row, ref c, minRow, minColPos, maxColPos);
		if (ret)
		{
			col = _columnIndex[c].Index;
		}

		return ret;
	}

	internal bool PrevCell(ref int row, ref int col) => PrevCell(ref row, ref col, 0, 0, ExcelPackage.MaxRows, ExcelPackage.MaxColumns);
	internal bool PrevCell(ref int row, ref int col, int minRow, int minColPos, int maxRow, int maxColPos)
	{
		if (!ClampColumnPositions(minColPos, ref maxColPos))
		{
			return false;
		}

		var c = GetPosition(col);
		return c >= 0
			? PrevCellInExistingColumn(ref row, ref col, c, minRow, minColPos, maxRow, maxColPos)
			: PrevCellBetweenColumns(ref row, ref col, ~c, minRow, minColPos, maxRow, maxColPos);
	}

	private bool PrevCellInExistingColumn(ref int row, ref int col, int c, int minRow, int minColPos, int maxRow, int maxColPos)
	{
		if (c != 0)
		{
			return GetPrevCellInColumn(ref row, ref col, c, minRow, minColPos, maxColPos);
		}

		if (col >= maxColPos || row == minRow)
		{
			return false;
		}

		row--;
		col = maxColPos;
		return PrevCell(ref row, ref col, minRow, minColPos, maxRow, maxColPos);
	}

	private bool PrevCellBetweenColumns(ref int row, ref int col, int c, int minRow, int minColPos, int maxRow, int maxColPos)
	{
		if (c != 0)
		{
			return GetPrevCellInColumn(ref row, ref col, c, minRow, minColPos, maxColPos);
		}

		if (col >= maxColPos || row <= 0)
		{
			return false;
		}

		col = maxColPos;
		row--;
		return PrevCell(ref row, ref col, minRow, minColPos, maxRow, maxColPos);
	}
	[SuppressMessage("Major Bug", "S2234:Arguments should be passed in the same order as the method parameters", Justification = "Upstream EPPlus behaviour; reordering the recursive call would change enumeration results.")]
	internal bool GetPrevCell(ref int row, ref int colPos, int startRow, int startColPos, int endColPos)
	{
		if (ColumnCount == 0)
		{
			return false;
		}

		if (--colPos >= startColPos)
		{
			return FindPrevCellFromColumn(ref row, ref colPos, startRow, startColPos, endColPos);
		}

		colPos = ColumnCount;
		row--;
		if (row < startRow)
		{
			Reset();
			return false;
		}

		return GetPrevCell(ref colPos, ref row, startRow, startColPos, endColPos);
	}

	private bool FindPrevCellFromColumn(ref int row, ref int colPos, int startRow, int startColPos, int endColPos)
	{
		var r = _columnIndex[colPos].GetNextRow(row);
		if (r == row) //Exists next Row
		{
			return true;
		}

		var (minRow, minCol) = r > row && r >= startRow ? (r, colPos) : (int.MaxValue, 0);
		if (SearchPrevCellBackward(ref row, ref colPos, startRow, startColPos, endColPos, ref minRow, ref minCol))
		{
			return true;
		}

		if (minRow == int.MaxValue || startRow < minRow)
		{
			return false;
		}

		row = minRow;
		colPos = minCol;
		return true;
	}

	private bool SearchPrevCellBackward(ref int row, ref int colPos, int startRow, int startColPos, int endColPos, ref int minRow, ref int minCol)
	{
		var c = colPos - 1;
		if (c >= startColPos && FindRowInColumnsBackward(row, startRow, c, startColPos, ref colPos, ref minRow, ref minCol))
		{
			return true;
		}

		if (row > startRow)
		{
			row--;
			return FindRowInColumnsBackward(row, startRow, endColPos, colPos + 1, ref colPos, ref minRow, ref minCol);
		}

		return false;
	}

	private bool FindRowInColumnsBackward(int row, int startRow, int c, int lowestColPos, ref int colPos, ref int minRow, ref int minCol)
	{
		while (c >= lowestColPos)
		{
			var r = _columnIndex[c].GetNextRow(row);
			if (r == row) //Exists next Row
			{
				colPos = c;
				return true;
			}

			if (r > row && r < minRow && r >= startRow)
			{
				minRow = r;
				minCol = c;
			}

			c--;
		}

		return false;
	}
}