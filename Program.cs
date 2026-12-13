using ClosedXML.Excel;
using System.Globalization;
using System.Text;

internal static class Program
{
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;

        if (args.Length == 0 || args.Contains("--help") || args.Contains("-h"))
        {
            ShowHelp();
            return args.Length == 0 ? 1 : 0;
        }

        string inputPath = args[0];
        string outputPath = args.Length >= 2
            ? args[1]
            : Path.ChangeExtension(inputPath, ".md");

        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Erro: arquivo não encontrado: {inputPath}");
            return 1;
        }

        string extension = Path.GetExtension(inputPath).ToLowerInvariant();
        if (extension is not ".xlsx" and not ".xlsm")
        {
            Console.Error.WriteLine("Formato não suportado. Use um arquivo .xlsx ou .xlsm.");
            return 1;
        }

        try
        {
            ConvertWorkbook(inputPath, outputPath);
            Console.WriteLine("Conversão concluída!");
            Console.WriteLine($"Arquivo gerado: {Path.GetFullPath(outputPath)}");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Falha na conversão: {ex.Message}");
            return 1;
        }
    }

    private static void ConvertWorkbook(string inputPath, string outputPath)
    {
        using var workbook = new XLWorkbook(inputPath);
        var markdown = new StringBuilder();

        markdown.AppendLine($"# {EscapeHeading(Path.GetFileNameWithoutExtension(inputPath))}");
        markdown.AppendLine();
        markdown.AppendLine($"> Convertido em {DateTime.Now:dd/MM/yyyy HH:mm}");
        markdown.AppendLine();

        bool hasContent = false;

        foreach (var worksheet in workbook.Worksheets)
        {
            var usedRange = worksheet.RangeUsed();
            if (usedRange is null)
                continue;

            hasContent = true;
            markdown.AppendLine($"## {EscapeHeading(worksheet.Name)}");
            markdown.AppendLine();

            int firstRow = usedRange.RangeAddress.FirstAddress.RowNumber;
            int lastRow = usedRange.RangeAddress.LastAddress.RowNumber;
            int firstColumn = usedRange.RangeAddress.FirstAddress.ColumnNumber;
            int lastColumn = usedRange.RangeAddress.LastAddress.ColumnNumber;

            // A primeira linha do intervalo utilizado será tratada como cabeçalho.
            AppendMarkdownTable(markdown, worksheet, firstRow, lastRow, firstColumn, lastColumn);
            markdown.AppendLine();
        }

        if (!hasContent)
            markdown.AppendLine("_A planilha não contém dados._");

        string? directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!string.IsNullOrWhiteSpace(directory))
            Directory.CreateDirectory(directory);

        File.WriteAllText(outputPath, markdown.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
    }

    private static void AppendMarkdownTable(
        StringBuilder markdown,
        IXLWorksheet worksheet,
        int firstRow,
        int lastRow,
        int firstColumn,
        int lastColumn)
    {
        for (int row = firstRow; row <= lastRow; row++)
        {
            markdown.Append('|');
            for (int column = firstColumn; column <= lastColumn; column++)
            {
                string value = GetCellText(worksheet.Cell(row, column));
                markdown.Append(' ').Append(EscapeCell(value)).Append(" |");
            }
            markdown.AppendLine();

            if (row == firstRow)
            {
                markdown.Append('|');
                for (int column = firstColumn; column <= lastColumn; column++)
                    markdown.Append(" --- |");
                markdown.AppendLine();
            }
        }
    }

    private static string GetCellText(IXLCell cell)
    {
        if (cell.IsEmpty())
            return string.Empty;

        // FormattedString preserva a apresentação de datas, moedas e percentuais.
        return cell.GetFormattedString(CultureInfo.GetCultureInfo("pt-BR")).Trim();
    }

    private static string EscapeCell(string value)
    {
        return value
            .Replace("\\", "\\\\")
            .Replace("|", "\\|")
            .Replace("\r\n", "<br>")
            .Replace("\n", "<br>")
            .Replace("\r", "<br>");
    }

    private static string EscapeHeading(string value) =>
        value.Replace("\\", "\\\\").Replace("#", "\\#").Replace("\r", " ").Replace("\n", " ");

    private static void ShowHelp()
    {
        Console.WriteLine("ExcelToMarkdown - converte planilhas Excel para Markdown (.md)");
        Console.WriteLine();
        Console.WriteLine("Uso:");
        Console.WriteLine("  ExcelToMarkdown <arquivo.xlsx> [arquivo-saida.md]");
        Console.WriteLine();
        Console.WriteLine("Exemplos:");
        Console.WriteLine("  ExcelToMarkdown \"C:\\Planilhas\\relatorio.xlsx\"");
        Console.WriteLine("  ExcelToMarkdown \"entrada.xlsx\" \"saida.md\"");
        Console.WriteLine();
        Console.WriteLine("Se o arquivo de saída não for informado, será criado um .md");
        Console.WriteLine("com o mesmo nome do Excel, na mesma pasta.");
        Console.WriteLine();
        Console.WriteLine("Formatos aceitos: .xlsx e .xlsm");
    }
}
