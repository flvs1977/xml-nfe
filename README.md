# Leitor de XML NF-e

Lê um ou vários XMLs de NF-e/NFC-e (arquivo, pasta ou ZIP) e gera um Excel com:

- **Resumo** — totais em fórmula (quantidade, ICMS, IPI, valor da NF)
- **Notas** — uma linha por nota, com emitente, destinatário e totais do XML
- **Itens** — produto, NCM, CFOP, quantidade e impostos
- **Duplicatas** — parcelas e vencimentos
- **Pagamentos** — meio e valor
- **Avisos** — XML inválido, evento ignorado ou resumo sem itens

A chave de acesso e o CNPJ/CPF ficam como texto, para o Excel não cortar os dígitos.

## Uso

```bash
pip install -r requirements.txt
python nfe_to_excel.py exemplos -o relatorio-nfe.xlsx
python nfe_to_excel.py nota.xml outra.xml -o saida.xlsx
python nfe_to_excel.py
```

Sem argumentos, abre uma janela para escolher os arquivos e o destino. No Windows, `abrir.bat` faz o mesmo.

Os XMLs em `exemplos/` são fictícios, só para testar a leitura.
