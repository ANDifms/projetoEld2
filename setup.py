import re
import pytesseract
from pdf2image import convert_from_path
from openpyxl import Workbook

# Caminho do PDF e do Poppler
pdf_path = "relatorio_entrega_celular.pdf"
poppler_path = r"C:\Users\Mateu\OneDrive\Desktop\projetos\proj_eld2\APIs\Release-25.07.0-0\poppler-25.07.0\Library\bin"

# Converte PDF em imagens
paginas = convert_from_path(pdf_path, dpi=300, poppler_path=poppler_path)

texto_extraido = ""
for pagina in paginas:
    texto_extraido += pytesseract.image_to_string(pagina, lang="por")

# ==========================
# EXPRESSÕES REGULARES
# ==========================
# CPF → 000.000.000-00
cpf = re.search(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", texto_extraido)

# Telefone → (67) 99999-9999 ou 67-9999-9999
telefone = re.search(r"(\(?\d{2}\)?[-\s]?\d{4,5}[-\s]?\d{4})", texto_extraido)

# MEI → número grande só de dígitos
mei = re.search(r"\b\d{15,20}\b", texto_extraido)  # MEI costuma ter 16 dígitos

# Número do chamado → só dígitos longos
chamado = re.search(r"\b\d{10,15}\b", texto_extraido)

# Centro de custo → geralmente 3 a 6 dígitos
custo = re.search(r"centro\s*de\s*custo[:\s]*([0-9]{3,6})", texto_extraido, re.IGNORECASE)

# Modelo → depois da palavra "celular" ou "aparelho"
modelo = re.search(r"(?:celular|aparelho)\s+([A-Za-z0-9 ]+)", texto_extraido, re.IGNORECASE)

# Nome → depois de "funcionário" ou "portador"
nome = re.search(r"(?:funcionário|colaborador|portador)\s+([A-ZÁÉÍÓÚÂÊÔÃÕÇa-z\s]+?)(?:,| portador| CPF)", texto_extraido)

# Cargo → se aparecer "Cargo:"
cargo = re.search(r"Cargo[:\s]+(.+)", texto_extraido, re.IGNORECASE)

# Setor → se aparecer "Setor:"
setor = re.search(r"Setor[:\s]+(.+)", texto_extraido, re.IGNORECASE)

# ==========================
# VALORES EXTRAÍDOS
# ==========================
cpf_val      = cpf.group(0).strip() if cpf else ""
telefone_val = telefone.group(1).strip() if telefone else ""
mei_val      = mei.group(0).strip() if mei else ""
chamado_val  = chamado.group(0).strip() if chamado else ""
custo_val    = custo.group(1).strip() if custo else ""
modelo_val   = modelo.group(1).strip() if modelo else ""
nome_val     = nome.group(1).strip() if nome else ""
cargo_val    = cargo.group(1).strip() if cargo else ""
setor_val    = setor.group(1).strip() if setor else ""

# ==========================
# SALVA NO EXCEL
# ==========================
wb = Workbook()
ws = wb.active
ws.title = "Informações"

ws.append([
    "Nome", "CPF", "Telefone", "Modelo", "MEI", "Cargo", "Setor", "Chamado", "Centro de custo"
])

ws.append([
    nome_val, cpf_val, telefone_val, modelo_val, mei_val, cargo_val, setor_val, chamado_val, custo_val
])

wb.save("saida.xlsx")
print("Planilha gerada com sucesso!")