import re
import os
import pytesseract
from pdf2image import convert_from_path
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from selecionar import escolher_pdf  # importa o arquivo do selecionar.py

# ----------------- Configurações -----------------
# Caminhos Poppler e Tesseract
poppler_path = r"C:\Users\Mateu\OneDrive\Desktop\projetos\proj_eld2\APIs\Release-25.07.0-0\poppler-25.07.0\Library\bin"
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Caminho fixo do Excel (sempre o mesmo)
excel_path = r"C:\Users\Mateu\OneDrive\Desktop\projetos\proj_eld2\saida.xlsx"

# ----------------- Escolhe PDF -----------------
pdf_path = escolher_pdf()
if not pdf_path:
    exit()
print("PDF selecionado:", pdf_path)

# ----------------- Converte PDF em texto -----------------
paginas = convert_from_path(pdf_path, dpi=300, poppler_path=poppler_path)
texto_extraido = "".join(pytesseract.image_to_string(pagina, lang="por") for pagina in paginas)
texto_extraido = texto_extraido.replace("\n", " ")  # remove quebras de linha

# ----------------- Expressões regulares -----------------
padroes = {
    "CPF": r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b",
    "Telefone": r"(\(?\d{2}\)?[-\s]?\d{4,5}[-\s]?\d{4})",
    "MEI": r"\bM[Ee][Ii1][:\s]*([0-9]{14,20})\b",  # apenas MEI
    "Chamado": r"\b\d{10,15}\b",
    "Centro de custo": r"centro\s*de\s*custo[:\s]*([0-9]{3,6})",
    "Modelo": r"(?:celular|aparelho)\s+([A-Za-z0-9 ]+)",
    "Nome": r"(?:funcionário|colaborador|portador)\s+([A-ZÁÉÍÓÚÂÊÔÃÕÇa-z\s]+?)(?:,| portador| CPF)",
    "Cargo": r"Cargo[:\s]+(.+)",
    "Setor": r"Setor[:\s]+(.+)"
}

# ----------------- Função para extrair valores -----------------
def extrair_valor(padrao, texto):
    resultado = re.search(padrao, texto, re.IGNORECASE)
    return resultado.group(1).strip() if resultado and resultado.groups() else (resultado.group(0).strip() if resultado else "")

# ----------------- Extração dos dados -----------------
dados = {chave: extrair_valor(padrao, texto_extraido) for chave, padrao in padroes.items()}

# ----------------- Corrige MEI/IMEI -----------------
imei = re.search(r'(?:IMEI|MEI|IME1)\s*[:\-]?\s*([\d/]+)', texto_extraido, re.IGNORECASE)
valor_mei = ""
if imei:
    valor_mei = imei.group(1)
    valor_mei = valor_mei.replace("/", "7")  # Corrige OCR
    valor_mei = re.sub(r'\D', '', valor_mei)  # Remove tudo que não for número
    print("IMEI:", valor_mei)
else:
    print("IMEI não encontrado.")

dados["MEI"] = valor_mei

# ----------------- Extrai Chamado -----------------
chamado_match = re.search(r'\b2025\d{6,11}\b', texto_extraido)
valor_chamado = chamado_match.group(0) if chamado_match else ""
print("Chamado extraido: ", valor_chamado)
dados["Chamado"] = valor_chamado

# ----------------- Abre ou cria planilha -----------------
if os.path.exists(excel_path):
    wb = load_workbook(excel_path)
    ws = wb.active
else:
    wb = Workbook()
    ws = wb.active
    ws.title = "Informações"
    ws.append(list(dados.keys()))  # cabeçalho

# ----------------- Adiciona dados -----------------
ws.append(list(dados.values()))

# ----------------- Ajusta largura das colunas -----------------
for i, chave in enumerate(dados.keys(), start=1):
    max_length = max(len(str(ws.cell(row=r, column=i).value)) for r in range(1, ws.max_row+1))
    ws.column_dimensions[get_column_letter(i)].width = max(max_length + 2, 15)

# ----------------- Salva planilha -----------------
wb.save(excel_path)
print("Dados adicionados com SUCESSO!! Planilha:", excel_path)