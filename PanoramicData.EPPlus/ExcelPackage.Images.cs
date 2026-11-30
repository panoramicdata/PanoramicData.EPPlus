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
	internal ImageInfo AddImage(byte[] image) => AddImage(image, null, "");
	internal ImageInfo AddImage(byte[] image, Uri uri, string contentType)
	{
		var hash = BitConverter.ToString(SHA1.HashData(image)).Replace("-", "");
		lock (_images)
		{
			if (_images.TryGetValue(hash, out var value))
			{
				value.RefCount++;
			}
			else
			{
				Packaging.ZipPackagePart imagePart;
				if (uri == null)
				{
					uri = GetNewUri(Package, "/xl/media/image{0}.jpg");
					imagePart = Package.CreatePart(uri, "image/jpeg", CompressionLevel.None);
				}
				else
				{
					imagePart = Package.CreatePart(uri, contentType, CompressionLevel.None);
				}

				var stream = imagePart.GetStream(FileMode.Create, FileAccess.Write);
				stream.Write(image, 0, image.GetLength(0));

				_images.Add(hash, new ImageInfo { Uri = uri, RefCount = 1, Hash = hash, Part = imagePart });
			}
		}

		return _images[hash];
	}
	internal ImageInfo LoadImage(byte[] image, Uri uri, Packaging.ZipPackagePart imagePart)
	{
		var hash = BitConverter.ToString(SHA1.HashData(image)).Replace("-", "");
		if (_images.TryGetValue(hash, out var value))
		{
			value.RefCount++;
		}
		else
		{
			_images.Add(hash, new ImageInfo { Uri = uri, RefCount = 1, Hash = hash, Part = imagePart });
		}

		return _images[hash];
	}
	internal void RemoveImage(string hash)
	{
		lock (_images)
		{
			if (_images.TryGetValue(hash, out var ii))
			{
				ii.RefCount--;
				if (ii.RefCount == 0)
				{
					Package.DeletePart(ii.Uri);
					_images.Remove(hash);
				}
			}
		}
	}
	internal ImageInfo GetImageInfo(byte[] image)
	{
		var hash = BitConverter.ToString(SHA1.HashData(image)).Replace("-", "");

		return _images.TryGetValue(hash, out var value) ? value : null;
	}
}
