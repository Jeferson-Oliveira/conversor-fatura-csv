# Conversor de Fatura Excel para CSV

Script em Python para ler uma fatura em `.xlsx` (ou `.xls` com `xlrd` instalado) e gerar um arquivo `.csv` contendo apenas as colunas:

- `Data`
- `Lançamento`
- `Parcelamento`
- `Valor`
- `Titularidade`

## Como executar

Você pode informar o **caminho do arquivo** ou o **diretório** onde a fatura está:

```bash
# Informando o caminho completo do arquivo
python3 converter_fatura.py "/caminho/para/fatura.xlsx"

# Informando apenas o diretório (converte todas as planilhas .xlsx/.xls da pasta)
python3 converter_fatura.py "/caminho/para/pasta_da_fatura"

# Ou executando sem argumentos (o script pede o caminho no terminal)
python3 converter_fatura.py
```

### Opções extras

- `--sep ";"`: gera o CSV separado por ponto e vírgula (útil para abrir direto no Excel em português).
- `-r` / `--recursivo`: ao informar uma pasta, inclui também as subpastas.
- `-o "/caminho/saida"`: define uma pasta de destino para todos os CSVs (quando a entrada for uma pasta) ou o caminho do CSV gerado (quando a entrada for um arquivo).

## Dependências

- Para `.xlsx`, o script funciona **diretamente com a biblioteca padrão do Python** (sem precisar instalar nada), e usa `openpyxl` automaticamente se estiver instalado.
- Para `.xls` (formato legado), instale as dependências opcionais:

```bash
pip install -r requirements.txt
```
