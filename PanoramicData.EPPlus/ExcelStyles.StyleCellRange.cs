using OfficeOpenXml.Style;

namespace OfficeOpenXml;

public sealed partial class ExcelStyles
{
	private void SetStyleCellRange(StyleBase sender, StyleChangeEventArgs e, ExcelAddressBase address, ExcelWorksheet ws, Dictionary<int, int> styleCashe)
	{
		var tmpCache = styleCashe;
		var rowCache = new Dictionary<int, int>(address.End.Row - address.Start.Row + 1);
		var colCache = new Dictionary<int, ExcelCoreValue>(address.End.Column - address.Start.Column + 1);
		ws._values.SetRangeValueSpecial(address.Start.Row, address.Start.Column, address.End.Row, address.End.Column,
			(List<ExcelCoreValue> list, int index, int row, int column, object _) =>
			{
				// Optimized GetStyleID
				var s = list[index]._styleId;
				if (s == 0 && !ws.ExistsStyleInner(row, 0, ref s))
				{
					s = GetCachedRowOrColumnStyleId(ws, rowCache, colCache, row, column);
				}

				list[index] = new ExcelCoreValue { _value = list[index]._value, _styleId = GetOrAddStyleId(sender, e, tmpCache, s) };
			},
			e);

	}

	private static int GetCachedRowOrColumnStyleId(ExcelWorksheet ws, Dictionary<int, int> rowCache, Dictionary<int, ExcelCoreValue> colCache, int row, int column)
	{
		// get row styleId with cache
		if (!rowCache.TryGetValue(row, out var s))
		{
			s = ws._values.GetValue(row, 0)._styleId;
			rowCache.Add(row, s);
		}

		if (s != 0)
		{
			return s;
		}

		// get column styleId with cache
		s = GetCachedColumnValue(ws, colCache, column)._styleId;
		return s != 0 ? s : GetPreviousColumnStyleId(ws, colCache, column);
	}

	private static ExcelCoreValue GetCachedColumnValue(ExcelWorksheet ws, Dictionary<int, ExcelCoreValue> colCache, int column)
	{
		if (!colCache.TryGetValue(column, out var val))
		{
			val = ws._values.GetValue(0, column);
			colCache.Add(column, val);
		}

		return val;
	}

	private static int GetPreviousColumnStyleId(ExcelWorksheet ws, Dictionary<int, ExcelCoreValue> colCache, int column)
	{
		int r = 0, c = column;
		if (!ws._values.PrevCell(ref r, ref c))
		{
			return 0;
		}

		var val = GetCachedColumnValue(ws, colCache, c);
		var colObj = (ExcelColumn)(val._value);
		return colObj != null && colObj.ColumnMax >= column ? val._styleId : 0; //Fixes issue 15174
	}
}
