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
 * Jan Källman		                Initial Release		        2009-10-01
 * Starnuto Di Topo & Jan Källman   Added stream constructors 
 *                                  and Load method Save as 
 *                                  stream                      2010-03-14
 * Jan Källman		License changed GPL-->LGPL 2011-12-27
 *******************************************************************************/
using Microsoft.Extensions.Configuration;
using OfficeOpenXml.Compatibility;
using OfficeOpenXml.Encryption;
using OfficeOpenXml.Utils;
using OfficeOpenXml.Utils.CompundDocument;
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace OfficeOpenXml;

/// <summary>
/// Compression level for the package's zip entries. Level1 to Level3 map to Fastest, Level9 to SmallestSize, and the others (including None) to Optimal.
/// </summary>
public enum CompressionLevel
{
	Level0 = 0,
	None = 0,
	Level1 = 1,
	BestSpeed = 1,
	Level2 = 2,
	Level3 = 3,
	Level4 = 4,
	Level5 = 5,
	Level6 = 6,
	Default = 6,
	Level7 = 7,
	Level8 = 8,
	BestCompression = 9,
	Level9 = 9,
}
/// <summary>
/// Represents an Excel 2007/2010 XLSX file package.  
/// This is the top-level object to access all parts of the document.
/// </summary>
/// <remarks>
/// <example>
/// <code>
///     FileInfo newFile = new FileInfo(outputDir.FullName + @"\sample1.xlsx");
/// 	if (newFile.Exists)
/// 	{
/// 		newFile.Delete();  // ensures we create a new workbook
/// 		newFile = new FileInfo(outputDir.FullName + @"\sample1.xlsx");
/// 	}
/// 	using (ExcelPackage package = new ExcelPackage(newFile))
///     {
///         // add a new worksheet to the empty workbook
///         ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("Inventory");
///         //Add the headers
///         worksheet.Cells[1, 1].Value = "ID";
///         worksheet.Cells[1, 2].Value = "Product";
///         worksheet.Cells[1, 3].Value = "Quantity";
///         worksheet.Cells[1, 4].Value = "Price";
///         worksheet.Cells[1, 5].Value = "Value";
///
///         //Add some items...
///         worksheet.Cells["A2"].Value = "12001";
///         worksheet.Cells["B2"].Value = "Nails";
///         worksheet.Cells["C2"].Value = 37;
///         worksheet.Cells["D2"].Value = 3.99;
///
///         worksheet.Cells["A3"].Value = "12002";
///         worksheet.Cells["B3"].Value = "Hammer";
///         worksheet.Cells["C3"].Value = 5;
///         worksheet.Cells["D3"].Value = 12.10;
///
///         worksheet.Cells["A4"].Value = "12003";
///         worksheet.Cells["B4"].Value = "Saw";
///         worksheet.Cells["C4"].Value = 12;
///         worksheet.Cells["D4"].Value = 15.37;
///
///         //Add a formula for the value-column
///         worksheet.Cells["E2:E4"].Formula = "C2*D2";
///
///            //Ok now format the values;
///         using (var range = worksheet.Cells[1, 1, 1, 5]) 
///          {
///             range.Style.Font.Bold = true;
///             range.Style.Fill.PatternType = ExcelFillStyle.Solid;
///             range.Style.Fill.BackgroundColor.SetColor(Color.DarkBlue);
///             range.Style.Font.Color.SetColor(Color.White);
///         }
///
///         worksheet.Cells["A5:E5"].Style.Border.Top.Style = ExcelBorderStyle.Thin;
///         worksheet.Cells["A5:E5"].Style.Font.Bold = true;
///
///         worksheet.Cells[5, 3, 5, 5].Formula = string.Format("SUBTOTAL(9,{0})", new ExcelAddress(2,3,4,3).Address);
///         worksheet.Cells["C2:C5"].Style.Numberformat.Format = "#,##0";
///         worksheet.Cells["D2:E5"].Style.Numberformat.Format = "#,##0.00";
///
///         //Create an autofilter for the range
///         worksheet.Cells["A1:E4"].AutoFilter = true;
///
///         worksheet.Cells["A1:E5"].AutoFitColumns(0);
///
///         // lets set the header text 
///         worksheet.HeaderFooter.oddHeader.CenteredText = "&amp;24&amp;U&amp;\"Arial,Regular Bold\" Inventory";
///         // add the page number to the footer plus the total number of pages
///         worksheet.HeaderFooter.oddFooter.RightAlignedText =
///         string.Format("Page {0} of {1}", ExcelHeaderFooter.PageNumber, ExcelHeaderFooter.NumberOfPages);
///         // add the sheet name to the footer
///         worksheet.HeaderFooter.oddFooter.CenteredText = ExcelHeaderFooter.SheetName;
///         // add the file path to the footer
///         worksheet.HeaderFooter.oddFooter.LeftAlignedText = ExcelHeaderFooter.FilePath + ExcelHeaderFooter.FileName;
///
///         worksheet.PrinterSettings.RepeatRows = worksheet.Cells["1:2"];
///         worksheet.PrinterSettings.RepeatColumns = worksheet.Cells["A:G"];
///
///          // Change the sheet view to show it in page layout mode
///           worksheet.View.PageLayoutView = true;
///
///         // set some document properties
///         package.Workbook.Properties.Title = "Invertory";
///         package.Workbook.Properties.Author = "Jan Källman";
///         package.Workbook.Properties.Comments = "This sample demonstrates how to create an Excel 2007 workbook using EPPlus";
///
///         // set some extended property values
///         package.Workbook.Properties.Company = "AdventureWorks Inc.";
///
///         // set some custom property values
///         package.Workbook.Properties.SetCustomPropertyValue("Checked by", "Jan Källman");
///         package.Workbook.Properties.SetCustomPropertyValue("AssemblyName", "EPPlus");
///
///         // save our new workbook and we are done!
///         package.Save();
///
///       }
///
///       return newFile.FullName;
/// </code>
/// More samples can be found at  <a href="https://github.com/JanKallman/EPPlus/">https://github.com/JanKallman/EPPlus/</a>
/// </example>
/// </remarks>
public sealed partial class ExcelPackage : IDisposable
{
	internal const bool preserveWhitespace = false;
	Stream _stream;
	private bool _isExternalStream;
	internal class ImageInfo
	{
		internal string Hash { get; set; }
		internal Uri Uri { get; set; }
		internal int RefCount { get; set; }
		internal Packaging.ZipPackagePart Part { get; set; }
	}
	internal Dictionary<string, ImageInfo> _images = [];
	#region Properties
	/// <summary>
	/// Extention Schema types
	/// </summary>
	internal const string schemaXmlExtension = "application/xml";
	internal const string schemaRelsExtension = "application/vnd.openxmlformats-package.relationships+xml";
	/// <summary>
	/// Main Xml schema name
	/// </summary>
	internal const string schemaMain = @"http://schemas.openxmlformats.org/spreadsheetml/2006/main";

	/// <summary>
	/// Relationship schema name
	/// </summary>
	internal const string schemaRelationships = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships";

	internal const string schemaDrawings = @"http://schemas.openxmlformats.org/drawingml/2006/main";
	internal const string schemaSheetDrawings = @"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
	internal const string schemaMarkupCompatibility = @"http://schemas.openxmlformats.org/markup-compatibility/2006";

	internal const string schemaMicrosoftVml = @"urn:schemas-microsoft-com:vml";
	internal const string schemaMicrosoftOffice = "urn:schemas-microsoft-com:office:office";
	internal const string schemaMicrosoftExcel = "urn:schemas-microsoft-com:office:excel";

	internal const string schemaChart = @"http://schemas.openxmlformats.org/drawingml/2006/chart";
	internal const string schemaHyperlink = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
	internal const string schemaComment = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
	internal const string schemaImage = @"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
	//Office properties
	internal const string schemaCore = @"http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
	internal const string schemaExtended = @"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
	internal const string schemaCustom = @"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
	internal const string schemaDc = @"http://purl.org/dc/elements/1.1/";
	internal const string schemaDcTerms = @"http://purl.org/dc/terms/";
	internal const string schemaDcmiType = @"http://purl.org/dc/dcmitype/";
	internal const string schemaXsi = @"http://www.w3.org/2001/XMLSchema-instance";
	internal const string schemaVt = @"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

	internal const string schemaMainX14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
	internal const string schemaMainXm = "http://schemas.microsoft.com/office/excel/2006/main";
	internal const string schemaXr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
	internal const string schemaXr2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2";

	//Pivottables
	internal const string schemaPivotTable = @"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
	internal const string schemaPivotCacheDefinition = @"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
	internal const string schemaPivotCacheRecords = @"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";

	//VBA
	internal const string schemaVBA = @"application/vnd.ms-office.vbaProject";
	internal const string schemaVBASignature = @"application/vnd.ms-office.vbaProjectSignature";

	internal const string contentTypeWorkbookDefault = @"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
	internal const string contentTypeWorkbookMacroEnabled = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
	internal const string contentTypeSharedString = @"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
	//Package reference
	private Packaging.ZipPackage? _package;
	internal ExcelWorkbook _workbook;
	/// <summary>
	/// Maximum number of columns in a worksheet (16384). 
	/// </summary>
	[SuppressMessage("Critical Code Smell", "S2339:Public constant members should not be used", Justification = "Public API: changing the constant to a property would break callers that use it in constant expressions.")]
	public const int MaxColumns = 16384;
	/// <summary>
	/// Maximum number of rows in a worksheet (1048576). 
	/// </summary>
	[SuppressMessage("Critical Code Smell", "S2339:Public constant members should not be used", Justification = "Public API: changing the constant to a property would break callers that use it in constant expressions.")]
	public const int MaxRows = 1048576;
	#endregion
	#region ExcelPackage Constructors
	/// <summary>
	/// Create a new instance of the ExcelPackage. 
	/// Output is accessed through the Stream property, using the <see cref="SaveAs(FileInfo)"/> method or later set the <see cref="File" /> property.
	/// </summary>
	public ExcelPackage()
	{
		Init();
		ConstructNewFile(null);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
	/// </summary>
	/// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
	public ExcelPackage(FileInfo newFile)
	{
		Init();
		File = newFile;
		ConstructNewFile(null);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing file or creates a new file. 
	/// </summary>
	/// <param name="newFile">If newFile exists, it is opened.  Otherwise it is created from scratch.</param>
	/// <param name="password">Password for an encrypted package</param>
	public ExcelPackage(FileInfo newFile, string password)
	{
		Init();
		File = newFile;
		ConstructNewFile(password);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing template.
	/// If newFile exists, it will be overwritten when the Save method is called
	/// </summary>
	/// <param name="newFile">The name of the Excel file to be created</param>
	/// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
	public ExcelPackage(FileInfo newFile, FileInfo template)
	{
		Init();
		File = newFile;
		CreateFromTemplate(template, null);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing template.
	/// If newFile exists, it will be overwritten when the Save method is called
	/// </summary>
	/// <param name="newFile">The name of the Excel file to be created</param>
	/// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
	/// <param name="password">Password to decrypted the template</param>
	public ExcelPackage(FileInfo newFile, FileInfo template, string password)
	{
		Init();
		File = newFile;
		CreateFromTemplate(template, password);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing template.
	/// </summary>
	/// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
	/// <param name="useStream">if true use a stream. If false create a file in the temp dir with a random name</param>
	public ExcelPackage(FileInfo template, bool useStream)
	{
		Init();
		CreateFromTemplate(template, null);
		if (useStream == false)
		{
			File = new FileInfo(Path.GetTempPath() + Guid.NewGuid().ToString() + ".xlsx");
		}
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a existing template.
	/// </summary>
	/// <param name="template">The name of the Excel template to use as the basis of the new Excel file</param>
	/// <param name="useStream">if true use a stream. If false create a file in the temp dir with a random name</param>
	/// <param name="password">Password to decrypted the template</param>
	public ExcelPackage(FileInfo template, bool useStream, string password)
	{
		Init();
		CreateFromTemplate(template, password);
		if (useStream == false)
		{
			File = new FileInfo(Path.GetTempPath() + Guid.NewGuid().ToString() + ".xlsx");
		}
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a stream
	/// </summary>
	/// <param name="newStream">The stream object can be empty or contain a package. The stream must be Read/Write</param>
	public ExcelPackage(Stream newStream)
	{
		Init();
		if (newStream.Length == 0)
		{
			_stream = newStream;
			_isExternalStream = true;
			ConstructNewFile(null);
		}
		else
		{
			Load(newStream);
		}
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a stream
	/// </summary>
	/// <param name="newStream">The stream object can be empty or contain a package. The stream must be Read/Write</param>
	/// <param name="Password">The password to decrypt the document</param>
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	public ExcelPackage(Stream newStream, string Password)
	{
		if (!(newStream.CanRead && newStream.CanWrite))
		{
			throw new Exception("The stream must be read/write");
		}

		Init();
		if (newStream.Length > 0)
		{
			Load(newStream, Password);
		}
		else
		{
			_stream = newStream;
			_isExternalStream = true;
			_package = new Packaging.ZipPackage(_stream);
			CreateBlankWb();
		}
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a stream
	/// </summary>
	/// <param name="newStream">The output stream. Must be an empty read/write stream.</param>
	/// <param name="templateStream">This stream is copied to the output stream at load</param>
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	public ExcelPackage(Stream newStream, Stream templateStream)
	{
		if (newStream.Length > 0)
		{
			throw new Exception("The output stream must be empty. Length > 0");
		}
		else if (!(newStream.CanRead && newStream.CanWrite))
		{
			throw new Exception("The stream must be read/write");
		}

		Init();
		Load(templateStream, newStream, null);
	}
	/// <summary>
	/// Create a new instance of the ExcelPackage class based on a stream
	/// </summary>
	/// <param name="newStream">The output stream. Must be an empty read/write stream.</param>
	/// <param name="templateStream">This stream is copied to the output stream at load</param>
	/// <param name="Password">Password to decrypted the template</param>
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	public ExcelPackage(Stream newStream, Stream templateStream, string Password)
	{
		if (newStream.Length > 0)
		{
			throw new Exception("The output stream must be empty. Length > 0");
		}
		else if (!(newStream.CanRead && newStream.CanWrite))
		{
			throw new Exception("The stream must be read/write");
		}

		Init();
		Load(templateStream, newStream, Password);
	}
	#endregion
	private static int _id = 1;
	private static Uri GetNewUri(Packaging.ZipPackage package, string sUri)
	{
		Uri uri;
		do
		{
			uri = new Uri(string.Format(sUri, _id++), UriKind.Relative);
		}
		while (package.PartExists(uri));
		return uri;
	}
	/// <summary>
	/// Init values here
	/// </summary>
	private void Init()
	{
		DoAdjustDrawings = true;
		Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);  //Add Support for codepage 1252

		var build = new ConfigurationBuilder()
			.SetBasePath(Directory.GetCurrentDirectory())
			.AddJsonFile("appsettings.json", true, false);
		var c = build.Build();

		var v = c["EPPlus:ExcelPackage:Compatibility:IsWorksheets1Based"];
		if (v != null)
		{
			if (Boolean.TryParse(v.ToLowerInvariant(), out var value))
			{
				Compatibility.IsWorksheets1Based = value;
			}
		}
	}
	/// <summary>
	/// Create a new file from a template
	/// </summary>
	/// <param name="template">An existing xlsx file to use as a template</param>
	/// <param name="password">The password to decrypt the package.</param>
	/// <returns></returns>
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	private void CreateFromTemplate(FileInfo template, string password)
	{
		template?.Refresh();
		if (template.Exists)
		{
			_stream ??= new MemoryStream();
			var ms = new MemoryStream();
			if (password != null)
			{
				ms = DecryptPackage(template, password);
			}
			else
			{
				WriteFileToStream(template.FullName, ms);
			}

			OpenPackage(ms, password, () => CompoundDocument.IsCompoundDocument(ms));
		}
		else
		{
			throw new Exception("Passed invalid TemplatePath to Excel Template");
		}
	}
	private void ConstructNewFile(string password)
	{
		var ms = new MemoryStream();
		_stream ??= new MemoryStream();
		File?.Refresh();
		if (File != null && File.Exists)
		{
			if (password != null)
			{
				ms = DecryptPackage(File, password);
			}
			else
			{
				WriteFileToStream(File.FullName, ms);
			}

			OpenPackage(ms, password, () => CompoundDocument.IsCompoundDocument(File));
		}
		else
		{
			_package = new Packaging.ZipPackage(ms);
			CreateBlankWb();
		}
	}

	private MemoryStream DecryptPackage(FileInfo file, string password)
	{
		Encryption.IsEncrypted = true;
		Encryption.Password = password;
		return new EncryptedPackageHandler().DecryptPackage(file, Encryption);
	}

	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	private void OpenPackage(Stream ms, string password, Func<bool> isCompoundDocument)
	{
		try
		{
			_package = new Packaging.ZipPackage(ms);
		}
		catch (Exception ex)
		{
			if (password == null && isCompoundDocument())
			{
				throw new Exception("Can not open the package. Package is an OLE compound document. If this is an encrypted package, please supply the password", ex);
			}
			else
			{
				throw;
			}
		}
	}
	/// <summary>
	/// Pull request from  perkuypers to read open Excel workbooks
	/// </summary>
	/// <param name="path">Path</param>
	/// <param name="stream">Stream</param>
	private static void WriteFileToStream(string path, Stream stream)
	{
		using var fileStream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
		var buffer = new byte[4096];
		int read;
		while ((read = fileStream.Read(buffer, 0, buffer.Length)) > 0)
		{
			stream.Write(buffer, 0, read);
		}
	}
	private void CreateBlankWb()
	{
		_ = Workbook.WorkbookXml; // this will create the workbook xml in the package
		_package.CreateRelationship(UriHelper.GetRelativeUri(new Uri("/xl", UriKind.Relative), Workbook.WorkbookUri), Packaging.TargetMode.Internal, schemaRelationships + "/officeDocument");
	}

	/// <summary>
	/// Returns a reference to the package
	/// </summary>
	public Packaging.ZipPackage Package => (_package);
	ExcelEncryption _encryption;
	/// <summary>
	/// Information how and if the package is encrypted
	/// </summary>
	public ExcelEncryption Encryption
	{
		get
		{
			_encryption ??= new ExcelEncryption();

			return _encryption;
		}
	}
	/// <summary>
	/// Returns a reference to the workbook component within the package.
	/// All worksheets and cells can be accessed through the workbook.
	/// </summary>
	public ExcelWorkbook Workbook
	{
		get
		{
			if (_workbook == null)
			{
				var nsm = CreateDefaultNSM();

				_workbook = new ExcelWorkbook(this, nsm);

				_workbook.GetExternalReferences();
				_workbook.GetDefinedNames();

			}

			return _workbook;
		}
	}
	/// <summary>
	/// Automaticlly adjust drawing size when column width/row height are adjusted, depending on the drawings editBy property.
	/// Default True
	/// </summary>
	public bool DoAdjustDrawings
	{
		get;
		set;
	}
	private static XmlNamespaceManager CreateDefaultNSM()
	{
		//  Create a NamespaceManager to handle the default namespace, 
		//  and create a prefix for the default namespace:
		NameTable nt = new();
		var ns = new XmlNamespaceManager(nt);
		ns.AddNamespace(string.Empty, schemaMain);
		ns.AddNamespace("d", schemaMain);
		ns.AddNamespace("r", schemaRelationships);
		ns.AddNamespace("c", schemaChart);
		ns.AddNamespace("vt", schemaVt);
		// extended properties (app.xml)
		ns.AddNamespace("xp", schemaExtended);
		// custom properties
		ns.AddNamespace("ctp", schemaCustom);
		// core properties
		ns.AddNamespace("cp", schemaCore);
		// core property namespaces 
		ns.AddNamespace("dc", schemaDc);
		ns.AddNamespace("dcterms", schemaDcTerms);
		ns.AddNamespace("dcmitype", schemaDcmiType);
		ns.AddNamespace("xsi", schemaXsi);
		ns.AddNamespace("x14", schemaMainX14);
		ns.AddNamespace("xm", schemaMainXm);
		ns.AddNamespace("xr2", schemaXr2);



		return ns;
	}

	#region SavePart
	/// <summary>
	/// Saves the XmlDocument into the package at the specified Uri.
	/// </summary>
	/// <param name="uri">The Uri of the component</param>
	/// <param name="xmlDoc">The XmlDocument to save</param>
	internal void SavePart(Uri uri, XmlDocument xmlDoc)
	{
		var part = _package.GetPart(uri);
		var stream = part.GetStream(FileMode.Create, FileAccess.Write);
		var xr = new XmlTextWriter(stream, Encoding.UTF8)
		{
			Formatting = Formatting.None
		};

		xmlDoc.Save(xr);
	}
	/// <summary>
	/// Saves the XmlDocument into the package at the specified Uri.
	/// </summary>
	/// <param name="uri">The Uri of the component</param>
	/// <param name="xmlDoc">The XmlDocument to save</param>
	internal void SaveWorkbook(Uri uri, XmlDocument xmlDoc)
	{
		var part = _package.GetPart(uri);
		if (Workbook.VbaProject == null)
		{
			if (part.ContentType != contentTypeWorkbookDefault)
			{
				part = _package.CreatePart(uri, contentTypeWorkbookDefault, Compression);
			}
		}
		else
		{
			if (part.ContentType != contentTypeWorkbookMacroEnabled)
			{
				var rels = part.GetRelationships();
				_package.DeletePart(uri);
				part = Package.CreatePart(uri, contentTypeWorkbookMacroEnabled);
				foreach (var rel in rels)
				{
					Package.DeleteRelationship(rel.Id);
					part.CreateRelationship(rel.TargetUri, rel.TargetMode, rel.RelationshipType);
				}
			}
		}

		var stream = part.GetStream(FileMode.Create, FileAccess.Write);
		var xr = new XmlTextWriter(stream, Encoding.UTF8)
		{
			Formatting = Formatting.None
		};

		xmlDoc.Save(xr);
	}

	#endregion

	#region Dispose
	/// <summary>
	/// Closes the package.
	/// </summary>
	[SuppressMessage("Critical Code Smell", "S1215:GC.Collect should not be called", Justification = "Upstream EPPlus releases large package buffers eagerly on dispose; removing it changes memory behaviour for callers.")]
	public void Dispose()
	{
		if (_package != null)
		{
			if (_isExternalStream == false && _stream != null && (_stream.CanRead || _stream.CanWrite))
			{
				CloseStream();
			}

			Packaging.ZipPackage.Close();
			_workbook?.Dispose();

			_package = null;
			_images = null;
			_file = null;
			_workbook = null;
			_stream = null;
			_workbook = null;
			GC.Collect();
		}
	}
	#endregion

	/// <summary>
	/// Compression option for the package
	/// </summary>        
	public CompressionLevel Compression
	{
		get
		{
			return Package.Compression;
		}
		set
		{
			Package.Compression = value;
		}
	}
	CompatibilitySettings _compatibility;
	/// <summary>
	/// Compatibility settings for older versions of EPPlus.
	/// </summary>
	public CompatibilitySettings Compatibility
	{
		get
		{
			_compatibility ??= new CompatibilitySettings(this);

			return _compatibility;
		}
	}
	#region GetXmlFromUri
	/// <summary>
	/// Get the XmlDocument from an URI
	/// </summary>
	/// <param name="uri">The Uri to the part</param>
	/// <returns>The XmlDocument</returns>
	internal XmlDocument GetXmlFromUri(Uri uri)
	{
		XmlDocument xml = new();
		var part = _package.GetPart(uri);
		XmlHelper.LoadXmlSafe(xml, part.GetStream());
		return xml;
	}
	#endregion
}