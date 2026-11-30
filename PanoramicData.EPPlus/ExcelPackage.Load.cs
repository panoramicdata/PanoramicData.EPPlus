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

	/// <summary>
	/// Saves and returns the Excel files as a bytearray.
	/// Note that the package is closed upon save
	/// </summary>
	/// <example>      
	/// Example how to return a document from a Webserver...
	/// <code> 
	///  ExcelPackage package=new ExcelPackage();
	///  /**** ... Create the document ****/
	///  Byte[] bin = package.GetAsByteArray();
	///  Response.ContentType = "Application/vnd.ms-Excel";
	///  Response.AddHeader("content-disposition", "attachment;  filename=TheFile.xlsx");
	///  Response.BinaryWrite(bin);
	/// </code>
	/// </example>
	/// <returns></returns>
	public byte[] GetAsByteArray() => GetAsByteArray(true);
	/// <summary>
	/// Saves and returns the Excel files as a bytearray
	/// Note that the package is closed upon save
	/// </summary>
	/// <example>      
	/// Example how to return a document from a Webserver...
	/// <code> 
	///  ExcelPackage package=new ExcelPackage();
	///  /**** ... Create the document ****/
	///  Byte[] bin = package.GetAsByteArray();
	///  Response.ContentType = "Application/vnd.ms-Excel";
	///  Response.AddHeader("content-disposition", "attachment;  filename=TheFile.xlsx");
	///  Response.BinaryWrite(bin);
	/// </code>
	/// </example>
	/// <param name="password">The password to encrypt the workbook with. 
	/// This parameter overrides the Encryption.Password.</param>
	/// <returns></returns>
	public byte[] GetAsByteArray(string password)
	{
		if (password != null)
		{
			Encryption.Password = password;
		}

		return GetAsByteArray(true);
	}
	internal byte[] GetAsByteArray(bool save)
	{
		if (save)
		{
			Workbook.Save();
			Packaging.ZipPackage.Close();
			_package.Save(_stream);
		}

		var byRet = new byte[Stream.Length];
		var pos = Stream.Position;
		Stream.Seek(0, SeekOrigin.Begin);
		Stream.ReadAtLeast(byRet.AsSpan(0, (int)Stream.Length), (int)Stream.Length, throwOnEndOfStream: false);

		//Encrypt Workbook?
		if (Encryption.IsEncrypted)
		{
			EncryptedPackageHandler eph = new();
			var ms = eph.EncryptPackage(byRet, Encryption);
			byRet = ms.ToArray();
		}

		Stream.Seek(pos, SeekOrigin.Begin);
		Stream.Close();
		return byRet;
	}
	/// <summary>
	/// Loads the specified package data from a stream.
	/// </summary>
	/// <param name="input">The input.</param>
	public void Load(Stream input) => Load(input, new MemoryStream(), null);
	/// <summary>
	/// Loads the specified package data from a stream.
	/// </summary>
	/// <param name="input">The input.</param>
	/// <param name="Password">The password to decrypt the document</param>
	public void Load(Stream input, string Password) => Load(input, new MemoryStream(), Password);
	/// <summary>
	/// 
	/// </summary>
	/// <param name="input"></param>    
	/// <param name="output"></param>
	/// <param name="Password"></param>
	private void Load(Stream input, Stream output, string Password)
	{
		//Release some resources:
		if (_package != null)
		{
			Packaging.ZipPackage.Close();
			_package = null;
		}

		if (_stream != null)
		{
			_stream.Close();
			_stream.Dispose();
			_stream = null;
		}

		_isExternalStream = true;
		if (input.Length == 0) // Template is blank, Construct new
		{
			_stream = output;
			ConstructNewFile(Password);
		}
		else
		{
			Stream ms;
			_stream = output;
			if (Password != null)
			{
				Stream encrStream = new MemoryStream();
				CopyStream(input, ref encrStream);
				EncryptedPackageHandler eph = new();
				Encryption.Password = Password;
				ms = eph.DecryptPackage((MemoryStream)encrStream, Encryption);
			}
			else
			{
				ms = new MemoryStream();
				CopyStream(input, ref ms);
			}

			OpenPackage(ms, Password, () => CompoundDocument.IsCompoundDocument((MemoryStream)_stream));
		}
		//Clear the workbook so that it gets reinitialized next time
		_workbook = null;
	}
	static readonly object _lock = new();
	internal int _worksheetAdd;
	/// <summary>
	/// Copies the input stream to the output stream.
	/// </summary>
	/// <param name="inputStream">The input stream.</param>
	/// <param name="outputStream">The output stream.</param>
	[SuppressMessage("Major Code Smell", "S112:General or reserved exceptions should never be thrown", Justification = "Published behaviour: callers may catch this exact exception type, so it is kept.")]
	internal static void CopyStream(Stream inputStream, ref Stream outputStream)
	{
		if (!inputStream.CanRead)
		{
			throw new Exception("Can not read from inputstream");
		}

		if (!outputStream.CanWrite)
		{
			throw new Exception("Can not write to outputstream");
		}

		if (inputStream.CanSeek)
		{
			inputStream.Seek(0, SeekOrigin.Begin);
		}

		const int bufferLength = 8096;
		var buffer = new Byte[bufferLength];
		lock (_lock)
		{
			var bytesRead = inputStream.Read(buffer, 0, bufferLength);
			// write the required bytes
			while (bytesRead > 0)
			{
				outputStream.Write(buffer, 0, bytesRead);
				bytesRead = inputStream.Read(buffer, 0, bufferLength);
			}

			outputStream.Flush();
		}
	}
}
