import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import io

st.set_page_config(page_title="Automação de Planilhas", layout="wide")

st.title("📊 Atualizador de Planilhas Energéticas")

# Interface de Upload
col1, col2, col3 = st.columns(3)
file1 = col1.file_uploader("1. Upload PASTA 1 (Destino)", type=["xlsx"])
file2 = col2.file_uploader("2. Upload PASTA 2 (Origem AA-AF)", type=["xlsx"])
file3 = col3.file_uploader("3. Upload PASTA 3 (Origem T-X)", type=["xlsx"])

if file1 and file2 and file3:
    if st.button("🚀 Processar e Atualizar Planilha"):
        with st.spinner("Realizando cruzamento de dados..."):
            try:
                # Lendo fontes e limpando nomes de colunas
                df_p2 = pd.read_excel(file2)
                df_p3 = pd.read_excel(file3)
                
                # Normaliza os nomes das colunas (remove espaços e deixa padrão)
                df_p2.columns = [str(c).strip() for c in df_p2.columns]
                df_p3.columns = [str(c).strip() for c in df_p3.columns]
                
                # Carregar Pasta 1 mantendo fórmulas
                f1_content = io.BytesIO(file1.read())
                wb = load_workbook(f1_content)
                ws = wb.active

                sucesso_p2 = 0
                sucesso_p3 = 0

                # Loop de preenchimento
                for row in range(2, ws.max_row + 1):
                    uc_p1 = ws.cell(row=row, column=3).value # Unidade Consumidora Coluna C
                    
                    if uc_p1:
                        uc_p1_str = str(uc_p1).strip()
                        
                        # Busca na Pasta 2
                        # Procuramos na coluna 3 (C) da Pasta 2
                        m2 = df_p2[df_p2.iloc[:, 2].astype(str).str.strip() == uc_p1_str]
                        if not m2.empty:
                            sucesso_p2 += 1
                            for c in range(27, 33): # Colunas AA(27) a AF(32)
                                ws.cell(row=row, column=c).value = m2.iloc[0, c-1]

                        # Busca na Pasta 3
                        # Procuramos na coluna 1 (A) da Pasta 3
                        m3 = df_p3[df_p3.iloc[:, 0].astype(str).str.strip() == uc_p1_str]
                        if not m3.empty:
                            sucesso_p3 += 1
                            # Origem T(20) a X(24) -> Destino AH(34) a AL(38)
                            for o, d in zip(range(20, 25), range(34, 39)):
                                ws.cell(row=row, column=d).value = m3.iloc[0, o-1]

                # Preparar download
                output = io.BytesIO()
                wb.save(output)
                output.seek(0)

                st.success(f"✅ Processamento concluído!")
                st.info(f"Encontramos {sucesso_p2} correspondências na Pasta 2 e {sucesso_p3} na Pasta 3.")
                st.download_button("📥 Baixar Pasta 1 Atualizada", output, "Pasta1_Preenchida.xlsx")
                
            except Exception as e:
                st.error(f"Erro detalhado: {e}")
