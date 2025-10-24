import os
import re
from pathlib import Path
import pytesseract
from pdf2image import convert_from_path
from openpyxl import Workbook
from datetime import datetime

# -------------------------
# CONFIG
# -------------------------
pasta_input = r"C:\Users\Mateu\OneDrive\Desktop\projetos\proj_eld2\rollout"   # <- ajuste aqui
poppler_path = r"C:\Users\Mateu\OneDrive\Desktop\projetos\proj_eld2\rollout"          # <- ajuste aqui (ou None se estiver no PATH)
tesseract_lang = "por"                            # ou "eng" / "por+eng" conforme disponível
dpi = 300

# -------------------------
# FUNÇÕES ÚTEIS
# -------------------------
def ocr_pdf(path_pdf):
    """Converte PDF em texto via pdf2image + pytesseract."""
    texto = []
    try:
        pages = convert_from_path(path_pdf, dpi=dpi, poppler_path=poppler_path)
        for p in pages:
            texto.append(pytesseract.image_to_string(p, lang=tesseract_lang))
    except Exception as e:
        print(f"[ERRO OCR] {path_pdf} -> {e}")
        return ""
    return "\n".join(texto)

# padrões regex
re_cpf = re.compile(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b")
re_phone = re.compile(r"(\(?\d{2}\)?[-\s]?\d{4,5}[-\s]?\d{4})")
# MEI/IMEI: muitos dígitos - tratar como sequência longa de dígitos (10+). Pode conter espaços ou hífens.
re_mei = re.compile(r"\b\d{10,20}\b")
# número do chamado: número longo (8+ dígitos). Ajuste conforme seu formato.
re_chamado = re.compile(r"\b\d{8,20}\b")
re_centro = re.compile(r"centro\s*de\s*custo[:\s]*([0-9]{2,6})", re.IGNORECASE)
# modelo: palavra(s) depois de celular/aparelho/telefone
re_modelo = re.compile(r"(?:aparelho|celular|telefone)\s+([A-Za-z0-9\-\/\s]+?)(?:,|\n|registrad|registrado|portador|CPF|meu|$)", re.IGNORECASE)
# cargo/setor pouco formatados
re_cargo = re.compile(r"cargo[:\s]*([A-Za-zÀ-ú0-9\s\-\/]+)", re.IGNORECASE)
re_setor = re.compile(r"setor[:\s]*([A-Za-zÀ-ú0-9\s\-\/]+)", re.IGNORECASE)

# tentativa heurística de nome: sequências com iniciais maiúsculas (2 a 5 palavras)
re_name_heur = re.compile(
    r"\b([A-ZÁÀÂÃÉÈÍÓÔÕÚÇ][a-záàâãéèíóôõúç]+(?:\s+[A-ZÁÀÂÃÉÈÍÓÔÕÚÇ][a-záàâãéèíóôõúç]+){1,4})\b"
)

def extrair_campos(texto):
    """Extrai campos do texto retornando dicionário."""
    # Normaliza espaços e quebras
    t = texto.replace("\r", "\n")
    t = re.sub(r"[ \t]+", " ", t)

    cpf = re_cpf.search(t)
    cpf_val = cpf.group(0) if cpf else ""

    phone = re_phone.search(t)
    phone_val = phone.group(1) if phone else ""

    # MEI/IMEI: primeiro número longo que não seja o CPF
    meis = re_mei.findall(t)
    mei_val = ""
    if meis:
        # escolhe o que não é CPF e com tamanho plausível (>11)
        for m in meis:
            if len(re.sub(r"\D", "", m)) > 11 and (cpf_val == "" or m not in cpf_val):
                mei_val = m
                break
        if not mei_val:
            mei_val = meis[0]

    # Chamado: procurar contexto "chamado" ou qualquer número longo que não seja CPF/MEI
    chamado_val = ""
    m_cham = re.search(r"(?:n[úu]mero|nº|numero)\s*(?:do\s*)?chamado[:\s]*([0-9]{6,20})", t, re.IGNORECASE)
    if m_cham:
        chamado_val = m_cham.group(1)
    else:
        # fallback: qualquer número longo (10-15 dígitos) que não seja CPF/MEI
        candidatos = re_chamado.findall(t)
        for c in candidatos:
            if cpf_val and c in cpf_val: 
                continue
            if mei_val and c in mei_val:
                continue
            chamado_val = c
            break

    centro_val = ""
    m_c = re_centro.search(t)
    if m_c:
        centro_val = m_c.group(1)

    # Modelo
    modelo_val = ""
    m_modelo = re_modelo.search(t)
    if m_modelo:
        modelo_val = m_modelo.group(1).strip()

    # Cargo/Setor
    cargo_val = ""
    setor_val = ""
    m_cargo = re_cargo.search(t)
    if m_cargo:
        cargo_val = m_cargo.group(1).strip()
    m_setor = re_setor.search(t)
    if m_setor:
        setor_val = m_setor.group(1).strip()

    # Nome: tenta encontrar próximo de palavras-chave, senão heurística
    nome_val = ""
    m_nome = re.search(r"(?:funcionário|portador|colaborador|entregue ao|entregue a|recebido por)\s+([A-ZÁÀÂÃÉÈÍÓÔÕÚÇ][^\n,]+)", t, re.IGNORECASE)
    if m_nome:
        # limpa sufixos estranhos
        candidate = m_nome.group(1).strip()
        candidate = re.split(r",|portador|CPF|\(|\n", candidate)[0].strip()
        # keep limited length
        if 2 <= len(candidate.split()) <= 6:
            nome_val = candidate

    if not nome_val:
        # heurística: buscar primeira ocorrência de 2+ palavras com inicial maiúscula
        m_heur = re_name_heur.search(t)
        if m_heur:
            nome_val = m_heur.group(1).strip()

    # captura trecho útil (para debugging)
    snippet = t[:400].replace("\n", " ").strip()

    return {
        "nome": nome_val,
        "cpf": cpf_val,
        "telefone": phone_val,
        "modelo": modelo_val,
        "mei": mei_val,
        "cargo": cargo_val,
        "setor": setor_val,
        "chamado": chamado_val,
        "centro_custo": centro_val,
        "snippet": snippet
    }

# -------------------------
# PROCESSA TODOS OS PDFs
# -------------------------
def processar_pasta(pasta):
    p = Path(pasta)
    pdfs = list(p.rglob("*.pdf"))  # inclui subpastas; use p.glob("*.pdf") para só topo
    if not pdfs:
        print("Nenhum PDF encontrado na pasta.")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Extração"
    header = [
        "arquivo","data_hora_processamento","nome","cpf","telefone","modelo","mei",
        "cargo","setor","chamado","centro_custo","snippet"
    ]
    ws.append(header)

    for i, arquivo in enumerate(pdfs, start=1):
        print(f"[{i}/{len(pdfs)}] Processando: {arquivo}")
        texto = ocr_pdf(str(arquivo))
        campos = extrair_campos(texto)

        ws.append([
            arquivo.name,
            datetime.now().isoformat(sep=" ", timespec="seconds"),
            campos["nome"],
            campos["cpf"],
            campos["telefone"],
            campos["modelo"],
            campos["mei"],
            campos["cargo"],
            campos["setor"],
            campos["chamado"],
            campos["centro_custo"],
            campos["snippet"]
        ])

    saida = Path("saida_todos.xlsx")
    wb.save(saida)
    print(f"Processamento finalizado. Planilha salva em: {saida.resolve()}")

# -------------------------
# RODA
# -------------------------
if __name__ == "__main__":
    processar_pasta(pasta_input)