import pdfplumber
import pandas as pd
import re

def extrair_gastos_e_verificar(pdf_path, output_excel, start_page=518, end_page=573):
    registros = []

    # Primeiro: coleta principal
    with pdfplumber.open(pdf_path) as pdf:
        for page_num in range(start_page - 1, end_page):
            page = pdf.pages[page_num]
            text = page.extract_text()

            if not text:
                continue

            linhas = text.split("\n")
            tipo_tributo = next((linha.strip() for linha in linhas if "IMPOSTO" in linha and "-" in linha), "Desconhecido")

            for linha in linhas:
                match = re.match(
                    r"^(\d+)\s+(.+?)\s+(indeterminado|não vigente|\d{2}/\d{2}/\d{4})\s+([\d\.]+|\.{3}|…)\s+([\d,]+|\.{3}|…)\s+([\d,]+|\.{3}|…)\s+([\d,]+|\.{3}|…)$",
                    linha
                )
                if match:
                    registros.append({
                        "número": match.group(1),
                        "nome": match.group(2),
                        "vigência": match.group(3),
                        "valor": match.group(4),
                        "% PIB": match.group(5),
                        "% arrecadação": match.group(6),
                        "% previdência": match.group(7),
                        "tributo": tipo_tributo,
                        "página": page_num + 1
                    })

    df = pd.DataFrame(registros)

    # Salva Excel
    df.to_excel(output_excel, index=False)
    print(f"✅ Coleta concluída com {len(df)} registros salvos em '{output_excel}'")

    # Agora: diagnóstico
    print("\n🔍 Verificando entradas perdidas...\n")
    coletados_set = set((r["número"], r["tributo"], r["página"]) for r in registros)

    with pdfplumber.open(pdf_path) as pdf:
        for page_num in range(start_page - 1, end_page):
            page = pdf.pages[page_num]
            text = page.extract_text()

            if not text:
                continue

            linhas = text.split("\n")
            tipo_tributo = next((linha.strip() for linha in linhas if "IMPOSTO" in linha and "-" in linha), "Desconhecido")

            for linha in linhas:
                if re.match(r"^\d+\s", linha):
                    numero = re.match(r"^(\d+)", linha).group(1)
                    chave = (numero, tipo_tributo, page_num + 1)
                    if chave not in coletados_set:
                        print(f"⚠️ Entrada não coletada — página {page_num+1}, tributo: {tipo_tributo}, linha: {linha}")

# Uso
input_pdf = "C:/Users/tjrgi/Downloads/pldo2026_anexoiv.pdf"
output_excel = "gastos_tributarios_com_verificacao.xlsx"
extrair_gastos_e_verificar(input_pdf, output_excel)

