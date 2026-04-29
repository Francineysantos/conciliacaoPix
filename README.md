# Ferramenta de conciliacao PIX (Itau x Razao)

Este repositorio contem o script `script_conciliacao_final.py`, que cruza o extrato PIX do Itau com a razao contabil do ERP e produz relatorios de conciliados e nao conciliados.

## Requisitos
- Python 3.10 ou superior
- Bibliotecas Python: `pandas`, `openpyxl`

Instalacao rapida dos pacotes:
```bash
pip install pandas openpyxl
```

## Entrada esperada
- Extrato do Itau em formato Excel (`.xlsx`). Pode ser um arquivo unico ou uma pasta que contenha varios extratos; o script escolhe o mais recente automaticamente.
- Razao contabil em formato Excel (`.xlsx`). Tambem pode ser um arquivo unico ou uma pasta.

Ambos os arquivos devem conter as colunas padrao fornecidas pelo banco/ERP. O script normaliza os nomes das colunas e extrai automaticamente os campos necessarios.

## Como executar
```bash
python script_conciliacao_final.py \
  --extrato caminho/para/extrato_itau \
  --razao caminho/para/razao \
  --saida resultados_conciliacao
```

### Exemplo rapido
Assumindo a estrutura de pastas padrao (subpastas `extrato_itau/` e `razao/` dentro do repositorio), basta executar:
```bash
python script_conciliacao_final.py
```
Os arquivos serao colocados em `resultados_conciliacao/`.

Parametros disponiveis:
- `--extrato`: caminho para arquivo ou pasta do extrato (padrao: `extrato_itau`)
- `--razao`: caminho para arquivo ou pasta da razao (padrao: `razao`)
- `--sheet-extrato`: nome da aba do extrato, se precisar forcar uma aba especifica
- `--sheet-razao`: nome da aba da razao, se precisar forcar uma aba especifica
- `--saida`: pasta onde os relatorios serao salvos (padrao: `resultados_conciliacao`)
- `--extrato-header`: indice zero-based da linha de cabecalho no extrato (padrao: `16`)
- `--razao-header`: indice zero-based da linha de cabecalho na razao (padrao: `4`)

Se a aba nao for informada, o script tenta encontrar a melhor combinacao com base em candidatos pre-definidos e no nome normalizado da aba.

## Fluxo de conciliacao
1. Limpeza da pasta de resultados anterior (se existir), evitando acumulacao de arquivos desatualizados.
2. Leitura dos arquivos Excel, normalizacao das colunas e enriquecimento de campos auxiliares (tokens).
3. Conciliacao por identificador completo (`E...`) quando disponivel em ambos os lados.
4. Conciliacao pelos 6 ultimos caracteres do identificador (`E...`) quando disponivel em ambos os lados.
5. Conciliacao por valor e data, utilizando heuristicas adicionais (tokens alpha/numerico) para lidar com duplicidades.
6. Consolidacao dos resultados em DataFrames de conciliados, nao conciliados e relatorios resumo.
7. Gravacao dos arquivos na pasta de saida, em formato `.xlsx` ou `.csv` quando a quantidade de linhas excede o limite do Excel.

Durante a execucao o terminal exibe o progresso de cada etapa.

## Relatorios gerados
- `conciliados_YYYYMMDD_HHMMSS.(xlsx|csv)`
- `nao_conciliados_itau_YYYYMMDD_HHMMSS.(xlsx|csv)`
- `nao_conciliados_razao_YYYYMMDD_HHMMSS.(xlsx|csv)`
- `resumo_conciliacao_YYYYMMDD_HHMMSS.xlsx`
- `relatorio_integridade_YYYYMMDD_HHMMSS.xlsx`

Os sufixos indicam o timestamp da execucao. O relatorio de integridade valida se o total de conciliados + nao conciliados confere com o total de registros lidos.

Estrutura tipica de saida:
```
resultados_conciliacao/
    conciliados_20241014_101500.xlsx
    nao_conciliados_itau_20241014_101500.xlsx
    nao_conciliados_razao_20241014_101500.xlsx
    resumo_conciliacao_20241014_101500.xlsx
    relatorio_integridade_20241014_101500.xlsx
```

## Dicas e solucoes de problemas
- Certifique-se de que as planilhas mantem o layout e colunas padrao fornecidas pelas fontes oficiais.
- Caso surja erro de coluna obrigatoria ausente, ajuste o valor de `--extrato-header` ou `--razao-header` para posicionar corretamente o cabecalho.
- Use `--sheet-extrato` ou `--sheet-razao` quando o arquivo possuir varias abas com nomes pouco convencionais.
- Para revisar rapidamente os parametros disponiveis, execute `python script_conciliacao_final.py --help`.

## Criar executavel (Windows)
1. Instale o PyInstaller: `pip install pyinstaller`.
2. Execute o script `build_exe.bat` (duplo clique ou via prompt): `build_exe.bat`.
3. O executavel `dist\conciliacao_pix.exe` sera criado; distribua apenas o arquivo da pasta `dist`.

Ao rodar o `.exe`, os relatorios serao gravados seguindo as mesmas regras do script original. Certifique-se de manter as pastas de entrada (`extrato_itau`, `razao`, etc.) acessiveis a partir do diretorio onde o executavel for executado.

Ao finalizar, o executavel exibira a mensagem "Pressione Enter para sair..." para que seja possivel revisar os logs antes de fechar a janela.

O executavel procura as pastas `extrato_itau` e `razao` primeiro no diretorio atual e, em seguida, no mesmo local em que o `.exe` foi colocado. Ajuste os caminhos com `--extrato` e `--razao` caso utilize outra estrutura.
