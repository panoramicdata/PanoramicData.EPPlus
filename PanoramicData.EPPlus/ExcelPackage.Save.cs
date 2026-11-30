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

public sealed partial class ExcelPackage
{
	#region Save  // ExcelPackage save

	/// <summary>
	/// Saves all the components back into the package.
	/// This method recursively calls the Save method on all sub-components.
	/// We close the package after the save is done.
	/// </summary>
	public void Save()
	{
		try
		{
			CloseStreamBeforeResave();
			Workbook.Save();
			if (File == null)
			{
				SaveToStream();
			}
			else
			{
				SaveToFile();
			}
		}
		catch (Exception ex) when (File != null)
		{
			throw new InvalidOperationException(string.Format("Error saving file {0}", File.FullName), ex);
		}
	}

	private void CloseStreamBeforeResave()
	{
		if (_stream is MemoryStream && _stream.Length > 0)
		{
			//Close any open memorystream and "renew" then. This can occure if the package is saved twice.
			//The stream is left open on save to enable the user to read the stream-property.
			//Non-memorystream streams will leave the closing to the user before saving a second time.
			CloseStream();
		}
	}

	private void SaveToStream()
	{
		if (Encryption.IsEncrypted)
		{
			var ms = new MemoryStream();
			_package.Save(ms);
			var file = ms.ToArray();
			EncryptedPackageHandler eph = new();
			var msEnc = eph.EncryptPackage(file, Encryption);
			CopyStream(msEnc, ref _stream);
		}
		else
		{
			_package.Save(_stream);
		}

		_stream.Flush();
		Packaging.ZipPackage.Close();
	}

	private void SaveToFile()
	{
		DeleteExistingFile();
		_package.Save(_stream);
		Packaging.ZipPackage.Close();
		if (Stream is MemoryStream stream)
		{
			WriteStreamToFile(stream);
		}
		else
		{
			System.IO.File.WriteAllBytes(File.FullName, GetAsByteArray(false));
		}
	}

	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	private void DeleteExistingFile()
	{
		if (!System.IO.File.Exists(File.FullName))
		{
			return;
		}

		try
		{
			System.IO.File.Delete(File.FullName);
		}
		catch (Exception ex)
		{
			throw new Exception(string.Format("Error overwriting file {0}", File.FullName), ex);
		}
	}

	private void WriteStreamToFile(MemoryStream stream)
	{
		var fi = new FileStream(File.FullName, FileMode.Create);
		//EncryptPackage
		if (Encryption.IsEncrypted)
		{
			var file = stream.ToArray();
			EncryptedPackageHandler eph = new();
			var ms = eph.EncryptPackage(file, Encryption);

			fi.Write(ms.ToArray(), 0, (int)ms.Length);
		}
		else
		{
			fi.Write(stream.ToArray(), 0, (int)Stream.Length);
		}

		fi.Close();
		fi.Dispose();
	}
	/// <summary>
	/// Saves all the components back into the package.
	/// This method recursively calls the Save method on all sub-components.
	/// The package is closed after it has ben saved
	/// d to encrypt the workbook with. 
	/// </summary>
	/// <param name="password">This parameter overrides the Workbook.Encryption.Password.</param>
	public void Save(string password)
	{
		Encryption.Password = password;
		Save();
	}
	/// <summary>
	/// Saves the workbook to a new file
	/// The package is closed after it has been saved        
	/// </summary>
	/// <param name="file">The file location</param>
	public void SaveAs(FileInfo file)
	{
		File = file;
		Save();
	}
	/// <summary>
	/// Saves the workbook to a new file
	/// The package is closed after it has been saved
	/// </summary>
	/// <param name="file">The file</param>
	/// <param name="password">The password to encrypt the workbook with. 
	/// This parameter overrides the Encryption.Password.</param>
	public void SaveAs(FileInfo file, string password)
	{
		File = file;
		Encryption.Password = password;
		Save();
	}
	/// <summary>
	/// Copies the Package to the Outstream
	/// The package is closed after it has been saved
	/// </summary>
	/// <param name="OutputStream">The stream to copy the package to</param>
	public void SaveAs(Stream OutputStream)
	{
		File = null;
		Save();

		if (OutputStream != _stream)
		{
			CopyStream(_stream, ref OutputStream);
		}
	}
	/// <summary>
	/// Copies the Package to the Outstream
	/// The package is closed after it has been saved
	/// </summary>
	/// <param name="OutputStream">The stream to copy the package to</param>
	/// <param name="password">The password to encrypt the workbook with. 
	/// This parameter overrides the Encryption.Password.</param>
	public void SaveAs(Stream OutputStream, string password)
	{
		Encryption.Password = password;
		SaveAs(OutputStream);
	}
	FileInfo _file;

	/// <summary>
	/// The output file. Null if no file is used
	/// </summary>
	public FileInfo File
	{
		get
		{
			return _file;
		}
		set
		{
			_file = value;
		}
	}
	/// <summary>
	/// Close the internal stream
	/// </summary>
	internal void CloseStream()
	{
		// Issue15252: Clear output buffer
		if (_stream != null)
		{
			_stream.Close();
			_stream.Dispose();
		}

		_stream = new MemoryStream();
	}
	/// <summary>
	/// The output stream. This stream is the not the encrypted package.
	/// To get the encrypted package use the SaveAs(stream) method.
	/// </summary>
	public Stream Stream => _stream;
	#endregion
}
