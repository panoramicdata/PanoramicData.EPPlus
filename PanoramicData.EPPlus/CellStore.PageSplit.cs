internal static class CellStorePages
{
	internal static int SplitPage(ColumnIndex columnIndex, int pagePos)
	{
		var page = columnIndex._pages[pagePos];
		if (page.Offset != 0)
		{
			var offset = page.Offset;
			page.Offset = 0;
			for (var r = 0; r < page.RowCount; r++)
			{
				page.Rows[r].Index -= (short)offset;
			}
		}
		//Find Split pos
		var splitPos = 0;
		for (var r = 0; r < page.RowCount; r++)
		{
			if (page.Rows[r].Index > CellStoreColumns.PageSize)
			{
				splitPos = r;
				break;
			}
		}

		var newPage = new PageIndex(page, 0, splitPos);
		var nextPage = new PageIndex(page, splitPos, page.RowCount - splitPos, (short)(page.Index + 1), page.Offset);

		for (var r = 0; r < nextPage.RowCount; r++)
		{
			nextPage.Rows[r].Index = (short)(nextPage.Rows[r].Index - CellStoreColumns.PageSize);
		}

		columnIndex._pages[pagePos] = newPage;
		if (columnIndex.PageCount + 1 > columnIndex._pages.Length)
		{
			var pageTmp = new PageIndex[columnIndex._pages.Length << 1];
			Array.Copy(columnIndex._pages, 0, pageTmp, 0, columnIndex.PageCount);
			columnIndex._pages = pageTmp;
		}

		Array.Copy(columnIndex._pages, pagePos + 1, columnIndex._pages, pagePos + 2, columnIndex.PageCount - pagePos - 1);
		columnIndex._pages[pagePos + 1] = nextPage;
		columnIndex.PageCount++;
		return pagePos + 1;
	}

	internal static void AdjustIndex(ColumnIndex columnIndex, int pagePos)
	{
		var page = columnIndex._pages[pagePos];
		//First Adjust indexes
		if (page.Offset + page.Rows[0].Index >= CellStoreColumns.PageSize ||
			page.Offset >= CellStoreColumns.PageSize ||
			page.Rows[0].Index >= CellStoreColumns.PageSize)
		{
			page.Index++;
			page.Offset -= CellStoreColumns.PageSize;
		}
		else if (page.Offset + page.Rows[0].Index <= -CellStoreColumns.PageSize ||
				 page.Offset <= -CellStoreColumns.PageSize ||
				 page.Rows[0].Index <= -CellStoreColumns.PageSize)
		{
			page.Index--;
			page.Offset += CellStoreColumns.PageSize;
		}
	}

	private static void AddPageRowOffset(PageIndex page, short offset)
	{
		for (var r = 0; r < page.RowCount; r++)
		{
			page.Rows[r].Index += offset;
		}
	}
}
