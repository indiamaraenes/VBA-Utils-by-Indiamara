# VBA-Utils-by-Indiamara

Coleção de códigos úteis em VBA para automação e otimização de tarefas no Excel e em outras aplicações do Microsoft Office. Inclui funções personalizadas, macros e exemplos para facilitar o desenvolvimento.

Os códigos estão em arquivos `.bas`, que podem ser importados no Editor do Visual Basic (VBE) do Excel, do Word ou do Access.

## Conteúdo

### Funções personalizadas

Em `vba-automacoes-oficio/funcoes_personalizadas/`:

- **`remover_acentos.bas`** — função `RemoverAcentos`, que substitui letras acentuadas por equivalentes sem acento (á, é, í, ó, ú, ç, ã e õ por a, e, i, o, u, c, a e o).
- **`soma_visivel.bas`** — função para somar apenas as células visíveis de um intervalo.

### Macros para Excel

Em `vba-automacoes-oficio/macros_excel/`:

- **`copia_dados.bas`** — macro para copiar dados entre planilhas ou pastas de trabalho.
- **`envia_email_outlook.bas`** — macro para enviar e-mail pelo Outlook.
- **`log_alteracoes.bas`** — macro para registrar alterações feitas na planilha.
- **`salva_abas_pdf.bas`** — macro para salvar abas da planilha em PDF.

### Integrações com o Office

Em `vba-automacoes-oficio/integracoes_office/`:

- **`access_exportar_dados.bas`** — código para exportar dados do Access.
- **`word_criar_documento.bas`** — código para criar um documento no Word.

### Segurança e auditoria

Em `vba-automacoes-oficio/seguranca_auditoria/`:

- **`log_alteracoes_planilha.bas`** — registro de alterações na planilha.
- **`proteger_planilhas.bas`** — proteção de planilhas.

### Manipulação de dados

Em `manipulacao-dados/`, o arquivo **`a.bas`**.

## Como usar

1. Abra o Editor do Visual Basic no aplicativo do Office (no Excel, pressione **Alt + F11**).
2. Importe o arquivo `.bas` desejado: no VBE, use **Arquivo > Importar Arquivo** e selecione o arquivo.
3. Chame a função ou execute a macro no seu projeto. Antes de rodar uma macro, revise o código e ajuste nomes de planilhas, intervalos e destinatários conforme a sua necessidade.

## Tecnologias utilizadas

- **VBA (Visual Basic for Applications)** — linguagem de todos os arquivos `.bas` do repositório.
- **Microsoft Excel, Word, Access e Outlook** — aplicativos do Microsoft Office nos quais os códigos são usados.

## Estrutura do projeto

```plaintext
├── README.md
├── manipulacao-dados/
│   └── a.bas
└── vba-automacoes-oficio/
    ├── funcoes_personalizadas/
    │   ├── remover_acentos.bas
    │   └── soma_visivel.bas
    ├── integracoes_office/
    │   ├── access_exportar_dados.bas
    │   └── word_criar_documento.bas
    ├── macros_excel/
    │   ├── copia_dados.bas
    │   ├── envia_email_outlook.bas
    │   ├── log_alteracoes.bas
    │   └── salva_abas_pdf.bas
    └── seguranca_auditoria/
        ├── log_alteracoes_planilha.bas
        └── proteger_planilhas.bas
```
