using OfficeOpenXml;

internal partial class CellStoreColumns
{
	internal void Clear(int fromRow, int fromCol, int rows, int columns) => Delete(fromRow, fromCol, rows, columns, false);
	internal void Delete(int fromRow, int fromCol, int rows, int columns) => Delete(fromRow, fromCol, rows, columns, true);
	internal void Delete(int fromRow, int fromCol, int rows, int columns, bool shift)
	{
		lock (_columnIndex)
		{
			if (columns > 0 && fromRow == 0 && rows >= ExcelPackage.MaxRows)
			{
				DeleteColumns(fromCol, columns, shift);
			}
			else
			{
				var toCol = fromCol + columns - 1;
				var pageFromRow = fromRow >> pageBits;
				for (var c = 0; c < ColumnCount; c++)
				{
					var column = _columnIndex[c];
					if (column.Index >= fromCol)
					{
						if (column.Index > toCol)
						{
							break;
						}

						DeleteRowsInColumn(column, fromRow, ref rows, shift, pageFromRow);
					}
				}
			}
		}
	}

	// A negative binary search result is the complement of the position the item would be inserted at.
	internal static int ToInsertionPoint(int position) => position < 0 ? ~position : position;

	// rows is by ref: a shift on one column reduces the rows deleted from the following columns.
	private void DeleteRowsInColumn(ColumnIndex column, int fromRow, ref int rows, bool shift, int pageFromRow)
	{
		var pagePos = ToInsertionPoint(column.GetPosition(fromRow));
		if (pagePos >= column.PageCount)
		{
			return;
		}

		var page = column._pages[pagePos];
		if (shift && ShiftPageIntoDeletedRows(column, page, pagePos, fromRow, ref rows))
		{
			return;
		}

		if (IsRowRangeInsidePage(page, fromRow, rows)) //The row is inside the page
		{
			DeleteRowsInPage(column, pagePos, fromRow, rows, shift);
		}
		else
		{
			UpdateOffsetsAfterDelete(column, pagePos, fromRow, rows, shift, pageFromRow);
		}
	}

	private static bool IsRowRangeInsidePage(PageIndex page, int fromRow, int rows) => page.RowCount > 0 && page.MinIndex <= fromRow + rows - 1 && page.MaxIndex >= fromRow;

	// Returns true when the deletion ends in the gap in front of the page, so nothing is left to delete.
	private bool ShiftPageIntoDeletedRows(ColumnIndex column, PageIndex page, int pagePos, int fromRow, ref int rows)
	{
		if (page.RowCount <= 0 || page.MinIndex <= fromRow || page.MaxIndex < fromRow + rows)
		{
			return false;
		}

		var o = page.MinIndex - fromRow;
		if (o < rows)
		{
			rows -= o;
			page.Offset -= o;
			UpdatePageOffset(column, pagePos, o);
			return false;
		}

		page.Offset -= rows;
		UpdatePageOffset(column, pagePos, rows);
		return true;
	}
}