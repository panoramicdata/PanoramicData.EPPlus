using System.Globalization;

namespace OfficeOpenXml;

public partial class ExcelAddressBase
{
	internal enum AddressType
	{
		Invalid,
		InternalAddress,
		ExternalAddress,
		InternalName,
		ExternalName,
		Formula,
		R1C1
	}

	internal static AddressType IsValid(string Address, bool r1c1 = false)
	{
		if (Address == "#REF!")
		{
			return AddressType.Invalid;
		}
		else if (double.TryParse(Address, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) //A double, no valid address
		{
			return AddressType.Invalid;
		}
		else if (ExcelAddressChecks.IsFormula(Address))
		{
			return AddressType.Formula;
		}
		else if (r1c1 && ExcelAddressR1C1.IsR1C1(Address))
		{
			return AddressType.R1C1;
		}
		else
		{
			return GetAddressOrNameType(Address);
		}
	}

	private static AddressType GetAddressOrNameType(string Address)
	{
		if (ExcelAddressTrySplitter.TrySplitAddress(Address, out var wb, out _, out var intAddress))
		{
			if (intAddress.Contains('[')) //Table reference
			{
				return GetAddressType(wb);
			}
			else if (intAddress.Contains(','))
			{
				intAddress = intAddress[..intAddress.IndexOf(',')];
			}

			return ExcelAddressChecks.IsAddress(intAddress)
				? GetAddressType(wb)
				: GetNameType(wb);
		}
		else
		{
			return AddressType.Invalid;
		}
	}

	private static AddressType GetAddressType(string wb)
		=> string.IsNullOrEmpty(wb) ? AddressType.InternalAddress : AddressType.ExternalAddress;

	private static AddressType GetNameType(string wb)
		=> string.IsNullOrEmpty(wb) ? AddressType.InternalName : AddressType.ExternalName;
}
