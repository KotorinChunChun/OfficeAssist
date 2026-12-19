namespace OfficeAssist;

internal static class ExcelAddress
{
    internal static string Output(int row, int column, int height, int width)
    {
        if (height == 0) return "出力行なし";
        if (row < 1 || column < 1 || height < 1 || width < 1 || row > 1048577 - height || column > 16385 - width)
            throw new InvalidDataException("出力範囲がExcelの上限を超えます。");
        static string Cell(int r, int c)
        {
            string name = "";
            while (c > 0) { c--; name = (char)('A' + c % 26) + name; c /= 26; }
            return name + r;
        }
        string start = Cell(row, column);
        return height == 1 && width == 1 ? start : start + ":" + Cell(row + height - 1, column + width - 1);
    }

    internal static string Display(dynamic range) => (string)range.Address[false, false, 1];
}
