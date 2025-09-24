import streamlit as st
import openpyxl
from datetime import datetime
import locale
import io
import re
import os

# Configure locale for Portuguese month names
try:
    # Try different locale variations for Portuguese
    for loc in ['pt_BR.UTF-8', 'pt_BR', 'Portuguese_Brazil.1252', 'Portuguese']:
        try:
            locale.setlocale(locale.LC_TIME, loc)
            break
        except locale.Error:
            continue
    else:
        # Fallback to default if none work
        locale.setlocale(locale.LC_TIME, '')
except:
    # If all fails, we'll handle month names manually
    pass

def clean_filename(text):
    """Clean text for use in filename by removing special characters and replacing spaces with underscores"""
    # Remove special characters and replace spaces with underscores
    cleaned = re.sub(r'[<>:"/\\|?*]', '', text)
    cleaned = re.sub(r'\s+', '_', cleaned.strip())
    return cleaned

def get_month_name_pt(month_num):
    """Get Portuguese month name"""
    months_pt = {
        1: 'janeiro', 2: 'fevereiro', 3: 'março', 4: 'abril',
        5: 'maio', 6: 'junho', 7: 'julho', 8: 'agosto',
        9: 'setembro', 10: 'outubro', 11: 'novembro', 12: 'dezembro'
    }
    return months_pt.get(month_num, 'janeiro')

def parse_datetime(date_time_str):
    """Parse date and time string in DD/MM/YYYY HH:MM format"""
    try:
        return datetime.strptime(date_time_str.strip(), '%d/%m/%Y %H:%M')
    except ValueError:
        raise ValueError(f"Formato de data inválido: {date_time_str}. Use o formato DD/MM/YYYY HH:MM")

def generate_filename(start_date_str, end_date_str, destination):
    """Generate filename in Portuguese format"""
    try:
        start_dt = parse_datetime(start_date_str)
        end_dt = parse_datetime(end_date_str)
        
        start_day = start_dt.day
        end_day = end_dt.day
        start_month = get_month_name_pt(start_dt.month)
        end_month = get_month_name_pt(end_dt.month)
        year = start_dt.year
        
        clean_destination = clean_filename(destination)
        
        if start_month == end_month:
            filename = f"{start_day} de {start_month} a {end_day} de {end_month} de {year} {clean_destination}.xlsx"
        else:
            filename = f"{start_day} de {start_month} a {end_day} de {end_month} de {year} {clean_destination}.xlsx"
        
        return filename
    except Exception as e:
        raise ValueError(f"Erro ao gerar nome do arquivo: {str(e)}")

def set_cell_value(sheet, cell_address, value):
    """Safely set cell value, handling merged cells"""
    try:
        cell = sheet[cell_address]
        # Check if cell is part of a merged range
        for merged_range in sheet.merged_cells.ranges:
            if cell.coordinate in merged_range:
                # Get the top-left cell of the merged range
                top_left = sheet.cell(merged_range.min_row, merged_range.min_col)
                top_left.value = value
                return
        # If not merged, set value directly
        cell.value = value
    except Exception as e:
        # Fallback: try to set the value directly
        try:
            sheet[cell_address] = value
        except:
            pass

def analyze_excel_structure(uploaded_file):
    """Analyze the Excel file structure to help identify correct cells"""
    try:
        workbook = openpyxl.load_workbook(uploaded_file)
        
        if "Modelo Formulário" not in workbook.sheetnames:
            return "❌ A planilha não contém a aba 'Modelo Formulário'"
        
        sheet = workbook["Modelo Formulário"]
        
        analysis = []
        analysis.append("📋 **ANÁLISE DA ESTRUTURA DA PLANILHA**\n")
        
        # Show merged cells
        analysis.append("🔗 **Células Mescladas encontradas:**")
        merged_ranges = list(sheet.merged_cells.ranges)
        if merged_ranges:
            for i, merged_range in enumerate(merged_ranges[:10], 1):  # Show first 10
                top_left = sheet.cell(merged_range.min_row, merged_range.min_col)
                analysis.append(f"{i}. {merged_range} → Valor: '{top_left.value}'")
        else:
            analysis.append("Nenhuma célula mesclada encontrada")
        
        analysis.append("\n📍 **Conteúdo das células que estamos preenchendo:**")
        cells_to_check = ['C8', 'C9', 'C10', 'C12', 'C14']
        for cell_addr in cells_to_check:
            try:
                cell = sheet[cell_addr]
                is_merged = any(cell.coordinate in merged_range for merged_range in sheet.merged_cells.ranges)
                merged_info = " (MESCLADA)" if is_merged else " (NORMAL)"
                analysis.append(f"- {cell_addr}{merged_info}: '{cell.value}'")
            except Exception as e:
                analysis.append(f"- {cell_addr}: ERRO - {e}")
        
        analysis.append("\n🔍 **Primeiras 15 linhas com conteúdo (para referência):**")
        for row in range(1, 16):
            row_content = []
            for col in range(1, 11):  # A até J
                try:
                    cell = sheet.cell(row=row, column=col)
                    if cell.value:
                        col_letter = openpyxl.utils.get_column_letter(col)
                        row_content.append(f"{col_letter}{row}: '{cell.value}'")
                except:
                    pass
            if row_content:
                analysis.append(f"Linha {row}: {' | '.join(row_content[:3])}")  # Show first 3 to avoid too much text
        
        return "\n".join(analysis)
        
    except Exception as e:
        return f"❌ Erro ao analisar planilha: {str(e)}"

def process_excel_file(uploaded_file, start_date, end_date, destination, km_percorrida, incidencia):
    """Process the Excel file and fill in the data"""
    try:
        # Load the workbook
        workbook = openpyxl.load_workbook(uploaded_file)
        
        # Check if the required sheet exists
        if "Modelo Formulário" not in workbook.sheetnames:
            raise ValueError("A planilha não contém a aba 'Modelo Formulário'")
        
        sheet = workbook["Modelo Formulário"]
        
        # Try to parse dates for datetime conversion, fall back to text if it fails
        try:
            start_dt = parse_datetime(start_date)
            set_cell_value(sheet, 'C8', start_dt)
        except:
            set_cell_value(sheet, 'C8', start_date)
        
        try:
            end_dt = parse_datetime(end_date)
            set_cell_value(sheet, 'C9', end_dt)
        except:
            set_cell_value(sheet, 'C9', end_date)
        
        # Fill in the other fields (merged cells)
        set_cell_value(sheet, 'C10', destination)    # C10:J10 → Destino
        set_cell_value(sheet, 'C12', km_percorrida)  # C12:J12 → KM Percorrida
        set_cell_value(sheet, 'C14', incidencia)     # C14:J14 → Incidência
        
        # Save to BytesIO
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        
        return output
        
    except Exception as e:
        raise ValueError(f"Erro ao processar a planilha: {str(e)}")

def main():
    st.title("📋 Editor de Declaração de Viagem")
    st.markdown("### Preencha os dados da viagem e baixe a declaração preenchida")
    
    # File upload section
    st.subheader("1️⃣ Upload do Arquivo Modelo")
    uploaded_file = st.file_uploader(
        "Selecione o arquivo Excel modelo (.xlsx)",
        type=['xlsx'],
        help="Faça upload do arquivo que contém a aba 'Modelo Formulário'"
    )
    
    if uploaded_file is not None:
        st.success(f"✅ Arquivo carregado: {uploaded_file.name}")
        
        # Add analysis button
        if st.button("🔍 Analisar Estrutura da Planilha", help="Mostra onde estão as células mescladas e o conteúdo atual"):
            with st.spinner("Analisando estrutura da planilha..."):
                analysis_result = analyze_excel_structure(uploaded_file)
                st.text(analysis_result)
    
    # Input form section
    st.subheader("2️⃣ Dados da Viagem")
    
    col1, col2 = st.columns(2)
    
    with col1:
        start_date = st.text_input(
            "Data e Hora de Início",
            placeholder="DD/MM/YYYY HH:MM",
            help="Exemplo: 20/09/2025 17:00"
        )
    
    with col2:
        end_date = st.text_input(
            "Data e Hora de Fim",
            placeholder="DD/MM/YYYY HH:MM",
            help="Exemplo: 21/09/2025 09:00"
        )
    
    destination = st.text_input(
        "Destino",
        placeholder="Ex.: Deputado Irapuan Pinheiro",
        help="Local de destino da viagem"
    )
    
    col3, col4 = st.columns(2)
    
    with col3:
        km_percorrida = st.text_input(
            "KM Percorrida",
            placeholder="Ex.: 88km",
            help="Distância percorrida na viagem"
        )
    
    with col4:
        incidencia = st.text_input(
            "Incidência",
            placeholder="Ex.: 0039208195",
            help="Número de incidência"
        )
    
    # Validation and processing section
    st.subheader("3️⃣ Gerar Declaração")
    
    if st.button("🔄 Preencher e Baixar", type="primary", use_container_width=True):
        # Validation
        errors = []
        
        if uploaded_file is None:
            errors.append("• Faça upload do arquivo modelo")
        
        if not start_date.strip():
            errors.append("• Preencha a data e hora de início")
        
        if not end_date.strip():
            errors.append("• Preencha a data e hora de fim")
        
        if not destination.strip():
            errors.append("• Preencha o destino")
        
        if not km_percorrida.strip():
            errors.append("• Preencha a KM percorrida")
        
        if not incidencia.strip():
            errors.append("• Preencha a incidência")
        
        if errors:
            st.error("❌ Corrija os seguintes erros:\n" + "\n".join(errors))
        else:
            try:
                # Generate filename
                filename = generate_filename(start_date, end_date, destination)
                
                # Process the Excel file
                with st.spinner("Processando a planilha..."):
                    output_file = process_excel_file(
                        uploaded_file, start_date, end_date, 
                        destination, km_percorrida, incidencia
                    )
                
                st.success("✅ Planilha processada com sucesso!")
                
                # Download button
                st.download_button(
                    label="📥 Baixar Declaração Preenchida",
                    data=output_file.getvalue(),
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                
                st.info(f"📁 Nome do arquivo: {filename}")
                
            except ValueError as e:
                st.error(f"❌ {str(e)}")
            except Exception as e:
                st.error(f"❌ Erro inesperado: {str(e)}")
    
    # Help section
    with st.expander("ℹ️ Instruções de Uso"):
        st.markdown("""
        **Como usar esta aplicação:**
        
        1. **Upload do Modelo**: Faça upload de um arquivo Excel (.xlsx) que contenha uma aba chamada "Modelo Formulário"
        
        2. **Preencha os Dados**: 
           - Datas devem estar no formato DD/MM/YYYY HH:MM (ex.: 20/09/2025 17:00)
           - Todos os campos são obrigatórios
        
        3. **Gerar Declaração**: Clique em "Preencher e Baixar" para processar o arquivo
        
        4. **Download**: Use o botão de download para salvar a declaração preenchida
        
        **Células que serão preenchidas no modelo:**
        - C8: Data e Hora de Início
        - C9: Data e Hora de Fim  
        - C10: Destino (célula mesclada C10:J10)
        - C12: KM Percorrida (célula mesclada C12:J12)
        - C14: Incidência (célula mesclada C14:J14)
        
        **Formato do nome do arquivo gerado:**
        - DD de MMMM a DD de MMMM de 2025 DESTINO.xlsx
        """)

import os
port = int(os.environ.get("PORT", 8501))  # Padrão 8501 para Streamlit
if __name__ == "__main__":
    st.run(["streamlit", "run", __file__, "--server.port", str(port), "--server.headless", "true"])