# 📄 Automatização da Carta de Ação Extrajudicial com Python

Este projeto automatiza a criação de cartas de notificação extrajudicial usando **Python**, permitindo gerar documentos `.docx` personalizados para cada cliente com apenas um clique. O objetivo é **reduzir erros manuais**, **economizar tempo** e **padronizar** a comunicação.

---

## 🚀 Funcionalidades

- 📥 Leitura da base de clientes em **Excel (.xlsx)**
- 🏷️ Preenchimento automático de um modelo **`.docx`**
- 🔢 **CPF formatado** (000.000.000-00)
- 🏠 Endereço completo (rua, número, bairro, cidade, UF, CEP)
- 📅 Datas formatadas automaticamente
- 💰 Inclusão de valores e totais
- 📄 Geração de **um arquivo por cliente**

---

## 🧰 Tecnologias Utilizadas

- **Python 3.x**
- `pandas` — leitura/manipulação de planilhas
- `python-docx` — edição do `.docx`
- `datetime` — datas e formatações
- **IDE:** Jupyter Notebook (Anaconda)

---

## 🔧 Processo

1. Receber a planilha de clientes em **`.xlsx`**  
2. Ler e higienizar as colunas com `pandas`  
3. Abrir o **modelo `.docx`** com placeholders  
4. Substituir os placeholders pelos dados da planilha  
5. Salvar **um `.docx` por cliente**

---

## 🧩 Código (principal)

```python
from docx import Document
from datetime import datetime
import pandas as pd

# 1) Ler planilha
tabela = pd.read_excel("base.xlsx")
tabela.columns = tabela.columns.str.strip()  # remove espaços dos nomes de colunas

# 2) Percorrer cada linha (cada cliente)
for linha in tabela.index:
    documento = Document("ejudicial.docx")

    # 3) Extrair campos da planilha
    nome = tabela.loc[linha, "XXXX"]
    CPF = tabela.loc[linha, "CCC"]
    rua = tabela.loc[linha, "ENDE"]
    numeroend = tabela.loc[linha, "EEE2"]
    bairro = tabela.loc[linha, "EEE3"]
    cidade = tabela.loc[linha, "EEE4"]
    UF = tabela.loc[linha, "EEE5"]
    CEP = tabela.loc[linha, "EEE6"]
    ficha = tabela.loc[linha, "FFFF"]
    mes_ano_inicial = tabela.loc[linha, "MESANOINI"]
    mes_ano_fim = tabela.loc[linha, "MESANOFIM"]
    parcelas = tabela.loc[linha, "PPPP"]
    valor_divida = tabela.loc[linha, "TDIVIDA"]

    # 4) Montar dicionário de substituição
    referencias = {
        "XXXX": str(nome),
        "CCC": f"{str(CPF).zfill(11)[:3]}.{str(CPF).zfill(11)[3:6]}.{str(CPF).zfill(11)[6:9]}-{str(CPF).zfill(11)[9:]}",
        "ENDE": str(rua),
        "EEE2": str(numeroend),
        "EEE3": str(bairro),
        "EEE4": str(cidade),
        "EEE5": str(UF),
        "EEE6": str(CEP),
        "FFFF": str(ficha),
        "MESANOINI": mes_ano_inicial.strftime("%Y-%m-%d") if hasattr(mes_ano_inicial, "strftime") else str(mes_ano_inicial),
        "MESANOFIM": mes_ano_fim.strftime("%Y-%m-%d") if hasattr(mes_ano_fim, "strftime") else str(mes_ano_fim),
        "PPPP": str(parcelas),
        "TDIVIDA": str(valor_divida),
        "DD": f"{datetime.now().day:02d}",
        "MM": f"{datetime.now().month:02d}",
        "AAAA": str(datetime.now().year),
    }

    # 5) Substituir placeholders em todos os parágrafos
    for paragrafo in documento.paragraphs:
        for run in paragrafo.runs:
            for codigo, valor in referencias.items():
                run.text = run.text.replace(codigo, valor)

    # (Opcional) Substituir também em tabelas, se o modelo tiver
    for tabela_doc in documento.tables:
        for linha_tab in tabela_doc.rows:
            for celula in linha_tab.cells:
                for paragrafo in celula.paragraphs:
                    for run in paragrafo.runs:
                        for codigo, valor in referencias.items():
                            run.text = run.text.replace(codigo, valor)

    # 6) Salvar o documento por cliente
    documento.save(f"contrato-{nome}.docx")
```

> 💡 Dicas de robustez:
> - Caso **MESANOINI/MESANOFIM** venham como texto no Excel, o `strftime` pode falhar; por isso há um `if hasattr(..., "strftime")`.
> - Para nomes de arquivos seguros, você pode limpar caracteres inválidos no `nome` antes de salvar.

---

## 📝 Estrutura esperada do **modelo `.docx`**

No arquivo `ejudicial.docx`, use os seguintes **placeholders** (exemplos):

```
Destinatário: XXXX
CPF/CNPJ: CCC
Endereço: ENDE, EEE2, EEE3, EEE4 - EEE5, CEP: EEE6

Referente ao pedido FFFF, com vencimentos de MESANOINI a MESANOFIM,
totalizando PPPP parcelas vencidas, no valor total de R$ TDIVIDA.

Data da notificação: DD/MM/AAAA
```

---

## ✔️ Resultado

Ao executar, o script cria um arquivo `.docx` **por cliente**, preenchendo dados, datas e valores com formatação pronta para envio.

---

## 🧱 Requisitos

- Python 3.x  
- `pip install pandas python-docx`  
- Modelo `ejudicial.docx` com os placeholders  
- Planilha `base.xlsx` com as colunas:  
  `XXXX, CCC, ENDE, EEE2, EEE3, EEE4, EEE5, EEE6, FFFF, MESANOINI, MESANOFIM, PPPP, TDIVIDA`

---

## 🛠️ Execução (exemplo)

```bash
python gerar_cartas.py
```

> Se estiver em **Jupyter**, basta rodar as células do notebook.

---

## 📎 Observações

- Este repositório não inclui dados reais por motivos de **privacidade**.  
- Adapte os nomes das colunas se sua planilha tiver títulos diferentes.  
- Se o modelo `.docx` tiver **tabelas**, o código já contempla a substituição dentro delas.

---





