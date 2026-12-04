import os
import re
import pandas as pd
from docxtpl import DocxTemplate
from tkinter import Tk, filedialog

# Abre janelinha do Windows pra escolher os arquivos
root = Tk()
root.withdraw()

print("Selecione a planilha Excel...")
CAMINHO_EXCEL = filedialog.askopenfilename(
    title="Selecione a planilha Excel",
    filetypes=[("Excel", "*.xlsx *.xls")]
)

print("Selecione o modelo do Word (.docx)...")
CAMINHO_MODELO = filedialog.askopenfilename(
    title="Selecione o modelo do Word",
    filetypes=[("Word", "*.docx")]
)

PASTA_SAIDA = "Modelo atualizado"
os.makedirs(PASTA_SAIDA, exist_ok=True)

# --- LEITURA E PREENCHIMENTO ---
df = pd.read_excel(CAMINHO_EXCEL)

# Repete Banca, Horário e Composição nas linhas de células mescladas
colunas_mescladas = ["Banca", "Horário", "Composição1", "Composição2"]
df[colunas_mescladas] = df[colunas_mescladas].ffill()
df = df.fillna("")

for index, linha in df.iterrows():
    nome_aluno = str(linha["Aluno"]).strip()
    if not nome_aluno:
        continue

    doc = DocxTemplate(CAMINHO_MODELO)

    contexto = {
        "banca": str(linha["Banca"]).strip(),
        "horario": str(linha["Horário"]).strip(),
        "composicao1": str(linha["Composição1"]).strip(),
        "composicao2": str(linha["Composição2"]).strip(),
        "nome": nome_aluno,
        "titulo": str(linha["Trabalho"]).strip(),
    }

    doc.render(contexto)

    nome_arquivo_limpo = re.sub(r'[\\/*?:"<>|]', "", nome_aluno)
    caminho_final = os.path.join(PASTA_SAIDA, f"Ficha_TCC_{nome_arquivo_limpo}.docx")

    doc.save(caminho_final)
    print(f"[{index + 1}] Ficha gerada: {caminho_final}")

print("\nConcluído! Todas as fichas foram geradas.")