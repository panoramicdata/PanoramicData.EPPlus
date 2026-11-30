using System.Xml;

namespace OfficeOpenXml.ConditionalFormatting;

/// <summary>
/// Where a cfvo node lives: the rule it belongs to and the worksheet area it applies to.
/// </summary>
/// <param name="RuleType">The conditional formatting rule type</param>
/// <param name="Address">The address the rule applies to</param>
/// <param name="Priority">The rule priority</param>
/// <param name="Worksheet">The worksheet holding the rule</param>
/// <param name="NamespaceManager">The namespace manager of the worksheet XML</param>
internal readonly record struct ExcelConditionalFormattingCfvoContext(
	eExcelConditionalFormattingRuleType RuleType,
	ExcelAddress Address,
	int Priority,
	ExcelWorksheet Worksheet,
	XmlNamespaceManager NamespaceManager);
