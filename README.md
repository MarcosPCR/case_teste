# Leitura de tabelas de preço de fornecedores (PDF → planilha)

Protótipo do case prático de Analista de IA e Automação de Processos. Lê o PDF de preços de um fornecedor e gera uma planilha com **produto, variação e preço**, mais uma fila de itens que uma pessoa precisa conferir antes de publicar.

O PDF de exemplo é fictício (Oficina Modelo Móveis, tabela nº 27). O desenho completo da solução, o discovery e o caminho até a produção estão no documento entregue junto com este código.

## Como funciona

Dois scripts em sequência:

1. `extrair_pdf.py` lê o PDF com PyMuPDF e grava, por página, o texto e cada palavra com suas coordenadas. Páginas sem texto (imagem escaneada) passam por OCR com Tesseract. O pdfplumber fica só como diagnóstico: neste PDF os preços são texto posicionado, não uma tabela marcada.
2. `montar_planilha.py` lê esse relatório, monta as linhas de preço aplicando regras fixas e grava a planilha.

O modelo não decide o preço que vai para a venda. As regras resolvem o que está escrito na própria tabela (herdar o nome do produto, aplicar a seção de correções, separar preço promocional de preço cheio), e uma pessoa confere o que é ambíguo.

## Como rodar

Requisitos: Python 3.10 ou superior e o programa **Tesseract** com o idioma português.

No Windows, instale o Tesseract (por exemplo, o instalador do projeto UB Mannheim), marque o idioma **Portuguese** durante a instalação e confirme que `tesseract --version` funciona no terminal.

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

python rodar.py
```

`rodar.py` executa as duas etapas em sequência e usa o PDF de exemplo por padrão. Para outro arquivo: `python rodar.py caminho\do\arquivo.pdf`.

Se preferir rodar uma etapa de cada vez:

```powershell
python extrair_pdf.py Case_IA_Tabela_de_Precos_Exemplo.pdf
python montar_planilha.py
```

Saídas na pasta `outputs/`:

| Arquivo | Conteúdo |
|---|---|
| `texto_extraido.txt` | Texto de cada página e o método usado (texto nativo ou OCR) |
| `relatorio_leitura.json` | Palavras com coordenadas, estado do OCR e candidatas a tabela |
| `tabela_precos.xlsx` | A planilha final |

Sem o Tesseract, o script não para: a página escaneada fica marcada como `ocr_unavailable` no relatório e a planilha sai sem ela.

## A planilha

| Aba | Conteúdo |
|---|---|
| `precos` | Uma linha por preço vendável: produto, variação, preço, código, status, medidas, página, origem (texto ou OCR), se precisa de conferência e observação |
| `excecoes` | A fila de conferência: tudo que não é preço limpo ou que veio de OCR |
| `tabela` | Fornecedor, número e vigência, IPI, regra do tecido do cliente, pagamento e a legenda dos status |

Status possíveis: `vigente`, `promocao`, `corrigido`, `fora_de_linha`, `sob_consulta`, `indisponivel` e `revisar`.

## Premissas

- **Uma linha por preço vendável.** Uma linha por produto, com as grades em colunas, esconderia item indisponível, "sob consulta" e correção.
- **Produto é a família; tamanho e acabamento ficam na variação.** O código do fornecedor continua numa coluna à parte. Se o sistema de destino cadastrar um item por código, a troca é pequena.
- **Preço sem IPI**.
- **A seção de correções vale sobre o valor impresso**, como diz a própria tabela. O valor impresso fica na observação.
- **Promoção:** o preço promocional fica na linha e o preço de retorno, com a data, na observação.
- **Preço ausente fica vazio**, nunca zero.
- **Preço suspeito é transcrito como está e marcado `revisar`.** O protótipo não corrige preço por conta própria.

## Limites conhecidos

- Os leitores das páginas de preço dependem do layout deste fornecedor (cabeçalho das grades e posição das listas de acabamento). Outro fornecedor exige outro mapeamento. É nesse ponto que a classificação de layout e o mapeamento de colunas por IA entrariam em produção.
- O OCR da página escaneada errou um acento ("Calcário"). A correção foi feita por uma pessoa e registrada na observação (`OCR_CORRECOES` em `montar_planilha.py`). Todas as linhas lidas por OCR ficam na fila de conferência.
- A regra de preço suspeito é simples (valor abaixo de metade dos vizinhos) e foi validada em um único PDF.
- Ainda não há um conjunto de tabelas reais já conferidas para medir a taxa de acerto.

## Ferramentas

Python, PyMuPDF, pdfplumber, Tesseract (pytesseract e Pillow) e openpyxl. O código foi desenvolvido com apoio de assistentes de IA, e a saída foi conferida contra o PDF.