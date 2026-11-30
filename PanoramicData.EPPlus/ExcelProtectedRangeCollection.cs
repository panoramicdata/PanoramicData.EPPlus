using OfficeOpenXml.Utils;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;

namespace OfficeOpenXml;

public class ExcelProtectedRangeCollection : XmlHelper, IEnumerable<ExcelProtectedRange>
{
	internal ExcelProtectedRangeCollection(XmlNamespaceManager nsm, XmlNode topNode, ExcelWorksheet ws)
		: base(nsm, topNode)
	{
		SchemaNodeOrder = ws.SchemaNodeOrder; //Fixed issue 15385
		foreach (XmlNode protectedRangeNode in topNode.SelectNodes("d:protectedRanges/d:protectedRange", nsm))
		{
			if (protectedRangeNode is not XmlElement)
			{
				continue;
			}

			_baseList.Add(new ExcelProtectedRange(protectedRangeNode.Attributes["name"].Value, new ExcelAddress(SqRefUtility.FromSqRefAddress(protectedRangeNode.Attributes["sqref"].Value)), nsm, topNode));
		}
	}

	private readonly List<ExcelProtectedRange> _baseList = [];

	public ExcelProtectedRange Add(string name, ExcelAddress address)
	{
		if (!ExistNode("d:protectedRanges"))
		{
			CreateNode("d:protectedRanges");
		}

		foreach (var pr in _baseList)
		{
			if (name.Equals(pr.Name, StringComparison.CurrentCultureIgnoreCase))
			{
				throw new InvalidOperationException($"A protected range with the namn {name} already exists");
			}
		}

		var newNode = TopNode.OwnerDocument.CreateElement("protectedRange", ExcelPackage.schemaMain);
		TopNode.SelectSingleNode("d:protectedRanges", NameSpaceManager).AppendChild(newNode);
		var item = new ExcelProtectedRange(name, address, NameSpaceManager, newNode);
		_baseList.Add(item);
		return item;
	}

	public void Clear()
	{
		DeleteNode("d:protectedRanges");
		_baseList.Clear();
	}

	public bool Contains(ExcelProtectedRange item) => _baseList.Contains(item);

	public void CopyTo(ExcelProtectedRange[] array, int arrayIndex) => _baseList.CopyTo(array, arrayIndex);

	public int Count => _baseList.Count;

	public bool Remove(ExcelProtectedRange item)
	{
		var rangesNode = TopNode.SelectSingleNode("d:protectedRanges", NameSpaceManager);
		var match = rangesNode?.SelectNodes("d:protectedRange", NameSpaceManager)
			.OfType<XmlElement>()
			.FirstOrDefault(element => IsSameRange(element, item));
		match?.ParentNode.RemoveChild(match);

		var removed = _baseList.Remove(item);
		if (_baseList.Count == 0)
		{
			DeleteNode("d:protectedRanges");
		}

		return removed;
	}

	// Compared in code rather than in an XPath predicate, so a name holding quotes cannot change the query.
	private static bool IsSameRange(XmlElement element, ExcelProtectedRange item)
		=> element.GetAttribute("name") == item.Name
			&& element.GetAttribute("sqref") == SqRefUtility.ToSqRefAddress(item.Address.Address);

	public int IndexOf(ExcelProtectedRange item) => _baseList.IndexOf(item);

	public void RemoveAt(int index) => _baseList.RemoveAt(index);

	public ExcelProtectedRange this[int index]
	{
		get
		{
			return _baseList[index];
		}
	}

	IEnumerator<ExcelProtectedRange> IEnumerable<ExcelProtectedRange>.GetEnumerator() => _baseList.GetEnumerator();

	System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => _baseList.GetEnumerator();
}
