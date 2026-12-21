# Case prático: tabela de preços de fornecedor (PDF) para planilha

Protótipo que lê uma tabela de preços em PDF e gera uma planilha com produto, variação e preço,
mais status e observação em cada linha. Feito para o case de Analista de IA e Automação de Processos da Novo Ambiente.

## Como rodar

```powershell
pip install openpyxl pdfplumber rapidocr-onnxruntime
python extrair_tabela.py entrada/Case_IA_Tabela_de_Precos_Exemplo.pdf saida
```

Coloque o PDF do case em `entrada/` (ele não está neste repositório: é material do processo seletivo).
O script também aceita um `.txt` com o texto já extraído (`entrada/tabela_27_texto_extraido.txt`) e não precisa de OCR nesse caso.

Gera em `saida/`: `precos_oficina_modelo_moveis_tabela_27.xlsx` (abas Preços, Pendências, Metadados, Log de validação)
e o mesmo conteúdo em `.csv`. A planilha é gerada pelo script, sem ajuste manual.

A apresentação (`saida/apresentacao_case.pdf`) foi gerada por `gerar_apresentacao.py` (precisa de `python-pptx`) e exportada para PDF.

## O que o protótipo faz

1. **Lê o PDF direto.** Páginas com texto usam `pdfplumber` na ordem de leitura (sem isso, a página de duas colunas sai misturada).
   Página que é só imagem (a 5, "Lançamentos 2027") passa por **OCR** e usa a posição de cada trecho para achar a coluna de cada valor.
2. **Interpreta três layouts**: grade de colunas (Grade 1–4 e Couro), lista com pontilhado e tabelas de lançamentos.
3. **Aplica a errata** impressa na tabela e as regras de promoção e de saída de linha.
4. **Valida**: preço fora do padrão da linha, grade que não sobe, valor sem centavos, número de colunas.
5. **Marca, não corrige em silêncio**: o valor impresso fica na planilha e a linha ganha status e observação.
6. **Nunca aprova OCR sozinho**: toda linha lida por OCR vai para a aba Pendências.

Resultado na tabela de exemplo: 105 linhas, 91 sem pendência e 14 na aba **Pendências** (7 por problemas no próprio PDF,
7 por virem de OCR). Rodando no PDF e no texto extraído, as 98 linhas de texto saem idênticas.

## Limites conhecidos

- As regras de leitura foram escritas para este layout. Outros fornecedores pedem a etapa de IA (ver apresentação, slide 5).
- O OCR perde acentos (lê "Jucara" em vez de "Juçara") e não leu a célula do traço na Grade 4 do Juçara. Por isso a página 5 sempre vai para revisão.
  PDF inteiro escaneado não foi testado.
- Não compara com a tabela anterior (nº 26), que não estava disponível.
- O nome do produto é assumido com duas palavras quando está na mesma linha do código (ex.: "Pufe Seixo").
- A estimativa de ganho na apresentação usa premissas minhas, a validar no discovery.

## Ferramentas usadas

- **Claude (Claude Code)**: gerou a maior parte do código e dos slides, com direção, conferência e publicação feitas por mim.
- **Python 3.13** com `openpyxl` (planilha), `pdfplumber` (leitura do PDF), `rapidocr-onnxruntime` (OCR) e `python-pptx` (apresentação).
- **Conector do Google Drive** para uma primeira leitura do PDF de exemplo.
- **PowerPoint**: exportação dos slides para PDF.
