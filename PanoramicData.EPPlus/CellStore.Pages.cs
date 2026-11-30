internal partial class CellStore<T>
{
	private void AddCell(ColumnIndex columnIndex, int pagePos, int pos, short ix, T value)
	{
		var pageItem = columnIndex._pages[pagePos];
		if (pageItem.RowCount == pageItem.Rows.Length)
		{
			if (pageItem.RowCount == PageSizeMax) //Max size-->Split
			{
				pagePos = CellStorePages.SplitPage(columnIndex, pagePos);
				if (columnIndex._pages[pagePos - 1].RowCount > pos)
				{
					pagePos--;
				}
				else
				{
					pos -= columnIndex._pages[pagePos - 1].RowCount;
				}

				pageItem = columnIndex._pages[pagePos];
			}
			else //Expand to double size.
			{
				var rowsTmp = new IndexItem[pageItem.Rows.Length << 1];
				Array.Copy(pageItem.Rows, 0, rowsTmp, 0, pageItem.RowCount);
				pageItem.Rows = rowsTmp;
			}
		}

		if (pos < pageItem.RowCount)
		{
			Array.Copy(pageItem.Rows, pos, pageItem.Rows, pos + 1, pageItem.RowCount - pos);
		}

		pageItem.Rows[pos] = new IndexItem { Index = ix, IndexPointer = _values.Count };
		_values.Add(value);
		pageItem.RowCount++;
	}
}
