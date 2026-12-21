# Case prático: tabela de preços de fornecedor (PDF) para planilha

Protótipo que lê o texto de uma tabela de preços em PDF e gera uma planilha com produto, variação e preço,
mais status e observação em cada linha. Feito para o case de Analista de IA e Automação de Processos da Novo Ambiente.

## Como rodar

```powershell
pip install openpyxl
python extrair_tabela.py entrada/tabela_27_texto_extraido.txt saida
```

Gera em `saida/`: `precos_oficina_modelo_moveis_tabela_27.xlsx` (abas Preços, Pendências, Metadados, Log de validação)
e o mesmo conteúdo em `.csv`. A planilha é gerada pelo script, sem ajuste manual.

A apresentação (`saida/apresentacao_case.pdf`) foi gerada por `gerar_apresentacao.py` (precisa de `python-pptx`) e exportada para PDF.

## O que o protótipo faz

1. **Lê** o texto extraído do PDF (`pdfplumber` é usado se você passar o `.pdf`; ver limites).
2. **Interpreta três layouts**: grade de colunas (Grade 1–4 e Couro), lista com pontilhado e células empilhadas (lançamentos).
3. **Aplica a errata** impressa na tabela e as regras de promoção e de saída de linha.
4. **Valida**: preço fora do padrão da linha, grade que não sobe, valor sem centavos, número de colunas.
5. **Marca, não corrige em silêncio**: o valor impresso fica na planilha e a linha ganha status e observação.

Resultado na tabela de exemplo: 105 linhas, 97 sem pendência e 8 na aba **Pendências** para conferência humana.

## Limites conhecidos

- As regras de leitura foram escritas para este layout. Outros fornecedores pedem a etapa de IA (ver apresentação, slide 5).
- A extração do texto do PDF foi feita fora do script (texto já extraído em `entrada/`). A leitura direta do `.pdf` com
  `pdfplumber` está no código, mas **não foi testada** com o PDF original; PDF escaneado precisaria de OCR.
- Não compara com a tabela anterior (nº 26), que não estava disponível.
- O nome do produto é assumido com duas palavras quando está na mesma linha do código (ex.: "Pufe Seixo").

## Ferramentas usadas

- **Claude (Claude Code)**: apoio para escrever o código, desenhar a solução e montar a apresentação.
- **Python 3.13** com `openpyxl` (planilha) e `python-pptx` (apresentação).
- **Conector do Google Drive** para ler o texto do PDF de exemplo.
- **PowerPoint**: conferência visual dos slides.
