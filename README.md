# 📄 Automação de Fichas de Avaliação de TCC

![Python](https://img.shields.io/badge/Python-3.8+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Status](https://img.shields.io/badge/Status-Conclu%C3%ADdo-brightgreen?style=for-the-badge)

Script em Python com interface gráfica simples (**Tkinter**) para automatizar o preenchimento em lote de fichas de avaliação de bancas de TCC (`.docx`) a partir de planilhas Excel (`.xlsx` / `.xls`).

Projetado para eliminar trabalho manual repetitivo na coordenação acadêmica, o script trata automaticamente células mescladas na planilha, limpa caracteres inválidos nos nomes dos arquivos e gera uma ficha individual pronta para cada aluno em segundos.

---

## ✨ Funcionalidades

* **Seleção dinâmica de arquivos:** Janela gráfica (`filedialog`) para escolher a planilha e o modelo do Word — sem caminhos fixos no código.
* **Tratamento de células mescladas:** Utiliza *forward fill* (`ffill`) do Pandas para replicar automaticamente informações de banca, horário e professores avaliadores para todos os alunos daquela banca.
* **Suporte a múltiplos avaliadores:** Preenche campos distintos para os professores da banca (`Composição1` e `Composição2`).
* **Higienização de nomes de arquivos:** Remove caracteres proibidos pelo sistema operacional (`\ / * ? : " < > |`) antes de salvar.
* **Multiplataforma:** Compatível com **Windows** e **Linux**.

---

## 🛠️ Tecnologias Utilizadas

* [Python 3](https://www.python.org/)
* [Pandas](https://pandas.pydata.org/) — leitura e manipulação da planilha Excel
* [OpenPyXL](https://openpyxl.readthedocs.io/) — engine para arquivos `.xlsx`
* [DocxTpl](https://docxtpl.readthedocs.io/) — renderização de templates `.docx` com Jinja2
* **Tkinter** — interface de seleção de arquivos nativa do Python

---

## 📋 Pré-requisitos dos Arquivos

### 1. Planilha Excel (`.xlsx` ou `.xls`)
A planilha deve conter as seguintes colunas (células mescladas nas colunas de banca, horário e composição são suportadas):

| Coluna | Descrição |
| :--- | :--- |
| `Banca` | Identificação ou número da banca |
| `Horário` | Horário da apresentação |
| `Composição1` | Nome do 1º professor avaliador |
| `Composição2` | Nome do 2º professor avaliador |
| `Aluno` | Nome completo do aluno |
| `Trabalho` | Título do TCC |

### 2. Modelo Word (`.docx`)
No seu documento modelo, insira as tags exatamente assim nos locais onde deseja o preenchimento automático:

* `{{ banca }}`
* `{{ horario }}`
* `{{ composicao1 }}`
* `{{ composicao2 }}`
* `{{ nome }}`
* `{{ titulo }}`

> **Dica:** Certifique-se de que o arquivo `.docx` não esteja salvo com rótulos de criptografia/confidencialidade corporativa (ex: *Interno*) que impeçam a leitura pelo Python.

---

## 🚀 Como Executar

### 1. Clone o repositório
```bash
git clone [https://github.com/Kauazinteo/automacao-fichas-tcc.git](https://github.com/Kauazinteo/automacao-fichas-tcc.git)
cd automacao-fichas-tcc
```

### 2. Crie e ative o ambiente virtual
No Windows (PowerShell):

```bash
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

No Linux (Ubuntu / Mint / Debian):

```bash
sudo apt update && sudo apt install python3-tk python3-venv
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Instale as dependências

```bash
pip install -r requirements.txt
```

### 4. Execute o script

```bash
python Automação.py
```

Selecione a planilha Excel na primeira janela.

Selecione o modelo Word (.docx) na segunda janela.

Aguarde a conclusão — todas as fichas geradas serão salvas automaticamente na pasta Modelo atualizado/.


🗺️ Melhorias Futuras já estão sendo analisadas!!

👨‍💻 Autor
Desenvolvido por Kauã Teodoro — GitHub
