# Transferência entre armazéns por CSV (TOTVS Protheus)

Importa um CSV para a **Transferência Mod. II (MATA261)** e preenche a grade automaticamente, para movimentar muitos produtos de uma vez sem digitar linha por linha.

## O que faz

Adiciona dois botões em **Outras Ações**, na tela de inclusão:

- **Importar CSV**: valida todas as linhas e só então preenche a grade. Se houver qualquer erro, nada é carregado e um CSV com a lista de erros é entregue ao usuário.
- **Baixar modelo CSV**: gera a planilha modelo na pasta escolhida.

A rotina não grava a movimentação. Depois de importar, o usuário confere a grade e clica em **Salvar**, que é a gravação padrão.

## Validações

- Formato do arquivo e quantidade
- Produto, armazém (NNR) e endereço (SBE)
- Obrigatoriedade de lote e endereço conforme o cadastro do produto
- Saldo disponível por lote (SB8), endereço (SBF) ou armazém (SB2), somando as linhas repetidas do próprio arquivo
- Data do movimento (`MV_ULMES` e `MV_DBLQMOV`)
- Origem igual ao destino e linhas duplicadas

## Layout do CSV

Separador `;`, decimal com vírgula, codificação ANSI (Windows-1252). A primeira linha é o cabeçalho.

| # | Coluna | Preenchimento |
|---|--------|---------------|
| 1 | Prod.Orig | obrigatório |
| 2 | Armazem Orig | obrigatório |
| 3 | Endereco Orig | se o produto controla localização |
| 4 | Prod.Destino | vazio = igual à origem |
| 5 | Armazem Destino | obrigatório |
| 6 | Endereco Destino | se o produto controla localização |
| 7 | Lote | se o produto controla rastro |
| 8 | Quantidade | obrigatório |
| 9 | Lote Destino | vazio = mesmo lote da origem |
| 10 | Justif. | opcional, exige o campo customizado `D3_XJUST` |

## Instalação

1. Compile o `M261BCHOI.prw`. O fonte é ANSI; envie o arquivo como está, sem converter.
2. Abra a Transferência Mod. II, clique em **Incluir** e procure os botões em **Outras Ações**.

`M261BCHOI` é um ponto de entrada. Se o seu ambiente já tem um, junte os botões em um único fonte em vez de substituir o existente.

## Configuração

| Item | Padrão | Para que serve |
|------|--------|----------------|
| Parâmetro `MV_XMAXCSV` (numérico, opcional) | 200 | Máximo de linhas por arquivo |
| `#Define TAM_CODNUM` no fonte | 0 (desligado) | Tamanho dos códigos numéricos, para repor os zeros que o Excel remove |

## Requisitos e limitações

- Release testada: **12.1.2510**
- Banco **SQL Server** (as consultas usam `WITH (NOLOCK)` e `PATINDEX`)
- Não trata número de série, potência, sub-lote nem item de grade
- Não verifica produto bloqueado (`B1_MSBLQL`)
- As colunas da grade são localizadas pelo nome do campo ou pelo título em português
- Regras próprias da empresa (bloqueio por grupo, produto ou armazém) podem ser incluídas em `ValidaCsv()`

## Aviso

Teste em homologação antes de usar em produção.

## Licença

MIT
