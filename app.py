import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import io

st.set_page_config(page_title="Automação de Planilhas", layout="centered")

st.title("📊 Processador de Unidades Consumidoras")
st.markdown("Preencha a **Pasta 1** automaticamente usando os dados das **Pastas 2 e 3**.")

# 1. ÁREA DE UPLOAD
st.sidebar.header("Arquivos de Entrada")
file1 = st.sidebar.file_uploader("Upload Pasta 1 (Destino)", type=["xlsx"])
file2 = st.sidebar.file_uploader("Upload Pasta 2 (Origem AA-AF)", type=["xlsx"])
file3 = st.sidebar.file_uploader("Upload Pasta 3 (Origem T-X)", type=["xlsx"])

if file1 and file2 and file3:
    if st.button("🚀 Iniciar Processamento"):
        with st.spinner("Cruzando dados... aguarde."):
            try:
                # Ler bases de busca
                df_p2 = pd.read_excel(file2)
                df_p3 = pd.read_excel(file3)
                
                # Carregar Pasta 1 para edição (mantendo fórmulas)
                # Precisamos ler o conteúdo do arquivo em memória
                file1_content = io.BytesIO(file1.read())
                wb = load_workbook(file1_content)
                ws = wb.active

                # Lógica de Cruzamento
                for row in range(2, ws.max_row + 1):
                    uc_p1 = ws.cell(row=row, column=3).value # Coluna C
                    
                    if uc_p1:
                        # Busca Pasta 2 (Busca na C, Copia AA:AF -> AA:AF)
                        match_p2 = df_p2[df_p2['Unidade Consumidora'] == uc_p1]
                        if not match_p2.empty:
                            for i, col_idx in enumerate(range(27, 33)): # AA até AF
                                ws.cell(row=row, column=col_idx).value = match_p2.iloc[0, col_idx-1]

                        # Busca Pasta 3 (Busca na A, Copia T:X -> AH:AL)
                        match_p3 = df_p3[df_p3['Unidade Consumidora'] == uc_p1]
                        if not match_p3.empty:
                            col_orig = range(20, 25) # T até X
                            col_dest = range(34, 39) # AH até AL
                            for o, d in zip(col_orig, col_dest):
                                ws.cell(row=row, column=d).value = match_p3.iloc[0, o-1]

                # Salvar em memória para o download
                output = io.BytesIO()
                wb.save(output)
                output.seek(0)

                st.success("✅ Planilha processada com sucesso!")
                
                st.download_button(
                    label="📥 Baixar Planilha Preenchida",
                    data=output,
                    file_name="Pasta1_Preenchida.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"Erro ao processar: {e}")
else:
    st.info("Aguardando o upload das 3 planilhas para começar.")
