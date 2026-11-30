using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using System.Text;

namespace PanoramicData.EPPlus.Test;

public partial class CalculationTests
{
	public static void TestAllWorkbooks()
	{
		StringBuilder sb = new();
		//Add sheets to test in this directory or change it to your testpath.
		var path = @"C:\temp\EPPlusTestark\workbooks";
		if (!Directory.Exists(path))
		{
			return;
		}

		foreach (var file in Directory.GetFiles(path, "*.xls*"))
		{
			sb.Append(GetOutput(file));
		}

		if (sb.Length > 0)
		{
			File.WriteAllText(string.Format("TestAllWorkooks{0}.txt", DateTime.Now.ToString("d") + " " + DateTime.Now.ToString("t")), sb.ToString());
			throw new InvalidOperationException("Test failed with\r\n\r\n" + sb);
		}
	}
	[TestMethod]
	public void CalculateDateMath()
	{
		using ExcelPackage package = new();
		var worksheet = package.Workbook.Worksheets.Add("Test");
		var dateCell = worksheet.Cells[2, 2];
		var date = new DateTime(2013, 1, 1);
		dateCell.Value = date;
		var quotedDateCell = worksheet.Cells[2, 3];
		quotedDateCell.Formula = $"\"{date:d}\"";
		var dateFormula = "B2";
		var dateFormulaWithMath = "B2+1";
		var quotedDateFormulaWithMath = $"\"{date:d}\"+1";
		var quotedDateReferenceFormulaWithMath = "C2+1";
		var expectedDate = 41275.0; // January 1, 2013
		var expectedDateWithMath = 41276.0; // January 2, 2013
		Assert.AreEqual(expectedDate, worksheet.Calculate(dateFormula));
		Assert.AreEqual(expectedDateWithMath, worksheet.Calculate(dateFormulaWithMath));
		Assert.AreEqual(expectedDateWithMath, worksheet.Calculate(quotedDateFormulaWithMath));
		Assert.AreEqual(expectedDateWithMath, worksheet.Calculate(quotedDateReferenceFormulaWithMath));
		var formulaCell = worksheet.Cells[2, 4];
		formulaCell.Formula = dateFormulaWithMath;
		formulaCell.Calculate();
		Assert.AreEqual(expectedDateWithMath, formulaCell.Value);
		formulaCell.Formula = quotedDateReferenceFormulaWithMath;
		formulaCell.Calculate();
		Assert.AreEqual(expectedDateWithMath, formulaCell.Value);
	}
	private static string GetOutput(string file)
	{
		using var pck = new ExcelPackage(new FileInfo(file));
		var fr = CaptureFormulaResults(pck);

		pck.Workbook.Calculate();
		var fileErr = new StreamWriter(new FileStream("c:\\temp\\err.txt", FileMode.Append));
		var nErrors = CompareResults(pck, fr, fileErr);

		fileErr.Close();
		return nErrors.ToString();
	}

	private static Dictionary<string, object> CaptureFormulaResults(ExcelPackage pck)
	{
		var fr = new Dictionary<string, object>();
		foreach (var ws in pck.Workbook.Worksheets.Where(w => w is not ExcelChartsheet))
		{
			foreach (var cell in ws.Cells.Where(c => !string.IsNullOrEmpty(c.Formula)))
			{
				fr.Add(ws.PositionID.ToString() + "," + cell.Address, cell.Value);
				ws.SetValueInner(cell.Start.Row, cell.Start.Column, null);
			}
		}

		return fr;
	}

	private static int CompareResults(ExcelPackage pck, Dictionary<string, object> fr, StreamWriter fileErr)
	{
		var nErrors = 0;
		ExcelWorksheet sheet = null;
		var adr = "";
		foreach (var cell in fr.Keys)
		{
			try
			{
				var spl = cell.Split(',');
				var ix = int.Parse(spl[0]);
				sheet = pck.Workbook.Worksheets[ix];
				adr = spl[1];
				CompareCell(sheet, adr, fr[cell], fileErr);
			}
			catch (Exception e)
			{
				fileErr.WriteLine("Exception cell " + sheet.Name + "!" + adr + "\t" + fr[cell].ToString() + "\t" + sheet.Cells[adr].Value + "\t" + e.Message);
				fileErr.WriteLine("***************************");
				fileErr.WriteLine(e.ToString());
				nErrors++;
			}
		}

		return nErrors;
	}

	private static void CompareCell(ExcelWorksheet sheet, string adr, object expected, StreamWriter fileErr)
	{
		var actual = sheet.Cells[adr].Value;
		if (IsComparableAsNumber(expected, actual))
		{
			var d1 = Convert.ToDouble(expected);
			var d2 = Convert.ToDouble(actual);
			if (!Equals(d1, d2))
			{
				fileErr.WriteLine("Diff cell " + sheet.Name + "!" + adr + "\t" + d1.ToString("R15") + "\t" + d2.ToString("R15"));
			}
		}
		else if ((expected ?? "").ToString() != (actual ?? "").ToString())
		{
			fileErr.WriteLine("String?  cell " + sheet.Name + "!" + adr + "\t" + (expected ?? "").ToString() + "\t" + (actual ?? "").ToString());
		}
	}

	private static bool IsComparableAsNumber(object expected, object actual)
		=> expected is double && (actual is double || actual is decimal || OfficeOpenXml.Compatibility.TypeCompat.IsPrimitive(actual));
}
