# ExcelToMarkdown

Aplicativo de linha de comando em C#/.NET para converter arquivos Excel em Markdown (`.md`).

## O que faz

- Lê todas as abas da pasta de trabalho.
- Converte cada aba em uma seção Markdown.
- Converte o intervalo preenchido de cada aba em uma tabela.
- Usa a primeira linha do intervalo preenchido como cabeçalho.
- Preserva a formatação exibida de datas, moedas e porcentagens.
- Escapa `|` e quebras de linha para não quebrar a tabela Markdown.
- Gera o arquivo em UTF-8.

## Requisitos

- Windows, Linux ou macOS.
- .NET 8 SDK instalado.
- Acesso à internet na primeira compilação para baixar a dependência ClosedXML pelo NuGet.

> O projeto aceita `.xlsx` e `.xlsm`. O formato antigo `.xls` não é suportado.

## Executar pelo Prompt de Comando ou PowerShell

Abra o terminal na pasta do projeto e execute:

```powershell
dotnet restore
dotnet run -- "C:\Planilhas\relatorio.xlsx"
```

O arquivo `relatorio.md` será criado na mesma pasta da planilha.

Para escolher o caminho e o nome da saída:

```powershell
dotnet run -- "C:\Planilhas\relatorio.xlsx" "C:\Planilhas\relatorio-convertido.md"
```

## Gerar um executável

Para publicar um executável Windows 64 bits:

```powershell
dotnet publish -c Release -r win-x64 --self-contained true
```

O executável será gerado em:

```text
bin\Release\net8.0\win-x64\publish\
```

Depois, você poderá executar diretamente:

```powershell
ExcelToMarkdown.exe "C:\Planilhas\relatorio.xlsx"
```

## Ajuda

```powershell
dotnet run -- --help
```

## Observações

- A primeira linha do intervalo utilizado em cada aba é considerada o cabeçalho da tabela.
- Células vazias são mantidas como células vazias.
- Formatação visual avançada do Excel (cores, bordas, imagens, gráficos e células mescladas) não é reproduzida no Markdown.
- Fórmulas são exportadas pelo valor calculado/salvo no arquivo Excel. Se o Excel não tiver recalculado uma fórmula, o valor disponível pode estar desatualizado ou vazio.
"# Excel-to-markdown" 
