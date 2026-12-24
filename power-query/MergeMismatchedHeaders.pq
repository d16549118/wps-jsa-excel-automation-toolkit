// Power Query M Script: Merge Excel workbooks in a folder by normalized header names
// Author: SmartGrid Studio (https://sheetvba.com/) | License: MIT
let
    Source = Folder.Files("D:\月度报表汇总\"),
    FilteredFiles = Table.SelectRows(
        Source,
        each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")
    ),
    ParseWorkbook = (fileContent as binary, fileName as text) as table =>
        let
            wb = Excel.Workbook(fileContent, null, true),
            firstSheet = wb{0}[Data],
            promoted = Table.PromoteHeaders(firstSheet, [PromoteAllScalars = true]),
            cleanHeader = Table.TransformColumnNames(
                promoted,
                each Text.Replace(
                        Text.Replace(
                            Text.Replace(Text.Trim(Text.Clean(_)), "（", "("),
                        "）", ")"),
                     " ", "")
            ),
            withSource = Table.AddColumn(cleanHeader, "来源文件", each fileName, type text)
        in
            withSource,
    ParsedList = Table.AddColumn(FilteredFiles, "ParsedTable", each ParseWorkbook([Content], [Name])),
    Combined = Table.Combine(ParsedList[ParsedTable])
in
    Combined
