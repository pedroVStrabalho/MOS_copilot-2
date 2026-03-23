from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass, asdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import List, Optional, Tuple
from zipfile import ZipFile

import streamlit as st
from dateutil.relativedelta import relativedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

APP_TITLE = "Leitor Financeiro MOS"
BASE_DIR = Path.cwd()
DATA_DIR = BASE_DIR / "mos_app_data"
UPLOAD_DIR = DATA_DIR / "uploads"
DB_DIR = DATA_DIR / "db"
EXPORT_DIR = DATA_DIR / "export"
EXCEL_PATH = EXPORT_DIR / "MOS_Fluxo_Master.xlsx"
TRANSACOES_JSON = DB_DIR / "transacoes.json"
REVISAO_JSON = DB_DIR / "revisao.json"

for folder in [DATA_DIR, UPLOAD_DIR, DB_DIR, EXPORT_DIR]:
    folder.mkdir(parents=True, exist_ok=True)


@dataclass
class Transacao:
    arquivo_origem: str
    hash_origem: str
    tipo: str
    categoria: str
    subcategoria: str
    descricao: str
    contraparte: str
    documento_numero: str
    competencia: str
    data_emissao: str
    data_vencimento: str
    data_caixa: str
    valor: float
    moeda: str
    observacoes: str
    confianca: float
    status: str
    mes_fluxo: str


@dataclass
class Revisao:
    arquivo_origem: str
    motivo: str
    trecho: str


def hash_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def load_json(path: Path, default):
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def save_json(path: Path, data) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def carregar_transacoes() -> List[Transacao]:
    return [Transacao(**x) for x in load_json(TRANSACOES_JSON, [])]


def salvar_transacoes(items: List[Transacao]) -> None:
    save_json(TRANSACOES_JSON, [asdict(x) for x in items])


def carregar_revisao() -> List[Revisao]:
    return [Revisao(**x) for x in load_json(REVISAO_JSON, [])]


def salvar_revisao(items: List[Revisao]) -> None:
    save_json(REVISAO_JSON, [asdict(x) for x in items])


def brl_to_float(text: str) -> Optional[float]:
    if not text:
        return None
    text = text.replace("R$", "").replace(" ", "").replace(".", "").replace(",", ".")
    text = re.sub(r"[^0-9\.-]", "", text)
    if not text:
        return None
    try:
        return float(Decimal(text))
    except (InvalidOperation, ValueError):
        return None


def normalizar_data(texto: str) -> Optional[str]:
    if not texto:
        return None
    texto = texto.strip()
    for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def mes_de_data(data_iso: Optional[str]) -> Optional[str]:
    if not data_iso:
        return None
    try:
        d = datetime.fromisoformat(data_iso).date()
        return f"{d.year:04d}-{d.month:02d}"
    except Exception:
        return None


def competencia_por_texto(texto: str) -> Optional[str]:
    m = re.search(r"(\d{2})/(\d{4})", texto or "")
    if m:
        return f"{m.group(2)}-{m.group(1)}"
    meses = {
        "janeiro":"01","fevereiro":"02","março":"03","marco":"03","abril":"04","maio":"05","junho":"06",
        "julho":"07","agosto":"08","setembro":"09","outubro":"10","novembro":"11","dezembro":"12"
    }
    low = (texto or "").lower()
    ano = re.search(r"(\d{4})", low)
    for nome, mm in meses.items():
        if nome in low and ano:
            return f"{ano.group(1)}-{mm}"
    return None


def rotulo_mes(ym: str) -> str:
    d = datetime.strptime(ym + "-01", "%Y-%m-%d")
    nomes = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
    return f"{nomes[d.month-1]}/{d.year}"


def janela_12_meses() -> List[str]:
    hoje = date.today().replace(day=1)
    inicio = hoje - relativedelta(months=6)
    return [f"{(inicio + relativedelta(months=i)).year:04d}-{(inicio + relativedelta(months=i)).month:02d}" for i in range(12)]


def extrair_texto_pdf(path: Path) -> str:
    if fitz is None:
        return ""
    try:
        doc = fitz.open(path)
        return "\n".join(page.get_text("text") for page in doc)
    except Exception:
        return ""


def extrair_texto_docx(path: Path) -> str:
    try:
        with ZipFile(path) as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        xml = re.sub(r"</w:p>", "\n", xml)
        return re.sub(r"<[^>]+>", "", xml)
    except Exception:
        return ""


def extrair_texto(path: Path) -> str:
    suf = path.suffix.lower()
    if suf == ".pdf":
        return extrair_texto_pdf(path)
    if suf == ".docx":
        return extrair_texto_docx(path)
    return ""


def primeiro(pattern: str, texto: str, flags: int = re.IGNORECASE) -> Optional[str]:
    m = re.search(pattern, texto, flags)
    return m.group(1).strip() if m else None


def parsear_nfse(texto: str, nome: str, hash_arquivo: str) -> Optional[Transacao]:
    numero = primeiro(r"Número da Nota.*?(\d{3,})", texto, re.IGNORECASE | re.DOTALL) or ""
    emissao = primeiro(r"(\d{2}/\d{2}/\d{4}) \d{2}:\d{2}:\d{2}", texto) or ""
    tomador = primeiro(r"TOMADOR DE SERVIÇOS.*?Nome/Razão Social:\s*(.+?)\s*CPF/CNPJ", texto, re.IGNORECASE | re.DOTALL) or ""
    descricao = primeiro(r"DISCRIMINAÇÃO DE SERVIÇOS\s*(.+?)\s*VALOR TOTAL DO SERVIÇO", texto, re.IGNORECASE | re.DOTALL) or f"NFS-e {numero}"
    valor = brl_to_float(primeiro(r"VALOR TOTAL DO SERVIÇO = R\$ ?([\d\.\,]+)", texto) or "")
    if valor is None:
        return None
    comp = competencia_por_texto(descricao) or mes_de_data(normalizar_data(emissao))
    return Transacao(
        arquivo_origem=nome,
        hash_origem=hash_arquivo,
        tipo="Receita",
        categoria="Receita Operacional",
        subcategoria="Taxa de Gestão",
        descricao=re.sub(r"\s+", " ", descricao).strip(),
        contraparte=tomador,
        documento_numero=numero,
        competencia=comp or "",
        data_emissao=normalizar_data(emissao) or "",
        data_vencimento="",
        data_caixa="",
        valor=valor,
        moeda="BRL",
        observacoes="Importado automaticamente de NFS-e",
        confianca=0.96,
        status="Pendente",
        mes_fluxo=comp or "",
    )


def parsear_darf(texto: str, nome: str, hash_arquivo: str) -> Optional[Transacao]:
    venc = primeiro(r"Pagar este documento até\s*(\d{2}/\d{2}/\d{4})", texto) or ""
    valor = brl_to_float(primeiro(r"Valor Total do Documento\s*([\d\.\,]+)", texto) or "")
    if valor is None:
        return None
    m = re.search(r"Composição do Documento de Arrecadação\s*(\d+)\s+(.+?)\s+[\d\.\,]+\s+[\d\.\,]+", texto, re.IGNORECASE | re.DOTALL)
    codigo = m.group(1).strip() if m else ""
    descricao = re.sub(r"\s+", " ", m.group(2)).strip() if m else "DARF"
    periodo = primeiro(r"CNPJ Razão Social\s*([A-Za-zçÇ]+/\d{4}|\d{2}/\d{2}/\d{4})\s+\d{2}/\d{2}/\d{4}", texto) or ""
    comp = competencia_por_texto(periodo) or mes_de_data(normalizar_data(venc))
    return Transacao(
        arquivo_origem=nome,
        hash_origem=hash_arquivo,
        tipo="Imposto",
        categoria="Impostos Federais",
        subcategoria="DARF",
        descricao=descricao,
        contraparte="Receita Federal",
        documento_numero=codigo,
        competencia=comp or "",
        data_emissao="",
        data_vencimento=normalizar_data(venc) or "",
        data_caixa=normalizar_data(venc) or "",
        valor=-abs(valor),
        moeda="BRL",
        observacoes="Importado automaticamente de DARF",
        confianca=0.95,
        status="Pendente",
        mes_fluxo=mes_de_data(normalizar_data(venc)) or comp or "",
    )


def parsear_guia_municipal(texto: str, nome: str, hash_arquivo: str) -> Optional[Transacao]:
    venc = primeiro(r"Vencimento\s*(\d{2}/\d{2}/\d{4})", texto) or ""
    valor = brl_to_float(primeiro(r"Total \(R\$\)\s*([\d\.\,]+)", texto) or "")
    if valor is None:
        valor = brl_to_float(primeiro(r"Valor do Documento\s*([\d\.\,]+)", texto) or "")
    if valor is None:
        return None
    receita = primeiro(r"Receita\s*(.+?)\s*(Outras Informações|Multa|Juros)", texto, re.IGNORECASE | re.DOTALL) or ""
    incidencia = primeiro(r"Incid[êe]ncia\s*([A-Za-z]{3}\s*/\s*\d{4}|\d{2}/\d{4})", texto) or ""
    comp = competencia_por_texto(incidencia) or mes_de_data(normalizar_data(venc))
    blob = (texto + " " + receita).lower()
    if "iss" in blob:
        categoria, sub, tipo, descricao = "Impostos Municipais", "ISS", "Imposto", "ISS"
    elif "tfe" in blob or "taxa de fiscalização" in blob:
        categoria, sub, tipo, descricao = "Taxas", "TFE", "Despesa", "Taxa de Fiscalização de Estabelecimento"
    else:
        categoria, sub, tipo, descricao = "Impostos Municipais", "Guia Municipal", "Imposto", receita or "Guia Municipal"
    return Transacao(
        arquivo_origem=nome,
        hash_origem=hash_arquivo,
        tipo=tipo,
        categoria=categoria,
        subcategoria=sub,
        descricao=descricao,
        contraparte="Prefeitura",
        documento_numero="",
        competencia=comp or "",
        data_emissao="",
        data_vencimento=normalizar_data(venc) or "",
        data_caixa=normalizar_data(venc) or "",
        valor=-abs(valor),
        moeda="BRL",
        observacoes="Importado automaticamente de guia municipal",
        confianca=0.93,
        status="Pendente",
        mes_fluxo=mes_de_data(normalizar_data(venc)) or comp or "",
    )


def inferir_categoria_boleto(texto: str) -> Tuple[str, str]:
    low = texto.lower()
    if "anbima" in low or "bradesco saúde" in low or "saúde" in low:
        return "Pessoal", "Plano de Saúde"
    if "agencia estado" in low or "factset" in low:
        return "Operacional", "Dados / Research"
    if "xpi" in low or "plataforma xp" in low:
        return "Operacional", "Plataformas"
    if "vexpenses" in low:
        return "Operacional", "SaaS"
    if "bhub" in low:
        return "Administrativo", "Contabilidade"
    return "Operacional", "Fornecedores"


def parsear_boleto(texto: str, nome: str, hash_arquivo: str) -> Optional[Transacao]:
    venc = primeiro(r"Vencimento\s*(\d{2}[\/\.]\d{2}[\/\.]\d{4})", texto) or ""
    valor = brl_to_float(primeiro(r"Valor do Documento\s*([\d\.\,]+)", texto) or "")
    if valor is None:
        return None
    benef = primeiro(r"Beneficiário\s*(.+?)\s*(Ag[êe]ncia|Data do Documento|Vencimento)", texto, re.IGNORECASE | re.DOTALL) or ""
    desc = (
        primeiro(r"Serviço/produto:\s*(.+)", texto, re.IGNORECASE)
        or primeiro(r"Detalhamento\s*(.+)", texto, re.IGNORECASE)
        or benef
        or "Boleto"
    )
    categoria, sub = inferir_categoria_boleto(texto + " " + desc + " " + benef)
    data_venc = normalizar_data(venc.replace(".", "/")) or ""
    comp = competencia_por_texto(desc) or mes_de_data(data_venc)
    return Transacao(
        arquivo_origem=nome,
        hash_origem=hash_arquivo,
        tipo="Despesa",
        categoria=categoria,
        subcategoria=sub,
        descricao=re.sub(r"\s+", " ", desc).strip(),
        contraparte=re.sub(r"\s+", " ", benef).strip(),
        documento_numero="",
        competencia=comp or "",
        data_emissao="",
        data_vencimento=data_venc,
        data_caixa=data_venc,
        valor=-abs(valor),
        moeda="BRL",
        observacoes="Importado automaticamente de boleto",
        confianca=0.80,
        status="Pendente",
        mes_fluxo=mes_de_data(data_venc) or comp or "",
    )


def processar_documento(path: Path, texto: str, hash_arquivo: str) -> Tuple[List[Transacao], List[Revisao]]:
    nome = path.name
    texto_limpo = re.sub(r"[ \t]+", " ", texto or "").strip()
    if not texto_limpo:
        return [], [Revisao(nome, "Não foi possível extrair texto. PDF escaneado ou imagem sem OCR.", "")]
    low = texto_limpo.lower()
    if "nota fiscal eletrônica de serviços" in low or "nfs-e" in low:
        tx = parsear_nfse(texto_limpo, nome, hash_arquivo)
        return ([tx], []) if tx else ([], [Revisao(nome, "NFS-e não estruturada corretamente.", texto_limpo[:1200])])
    if "documento de arrecadação de receitas federais" in low or "darf" in low:
        tx = parsear_darf(texto_limpo, nome, hash_arquivo)
        return ([tx], []) if tx else ([], [Revisao(nome, "DARF não estruturado corretamente.", texto_limpo[:1200])])
    if "prefeitura do município de são paulo" in low or "secretaria municipal da fazenda" in low:
        tx = parsear_guia_municipal(texto_limpo, nome, hash_arquivo)
        return ([tx], []) if tx else ([], [Revisao(nome, "Guia municipal não estruturada corretamente.", texto_limpo[:1200])])
    if "recibo do pagador" in low or "valor do documento" in low:
        tx = parsear_boleto(texto_limpo, nome, hash_arquivo)
        return ([tx], []) if tx else ([], [Revisao(nome, "Boleto não estruturado corretamente.", texto_limpo[:1200])])
    return [], [Revisao(nome, "Documento sem regra pronta.", texto_limpo[:1200])]


def ja_importado(file_hash: str, transacoes: List[Transacao]) -> bool:
    return any(t.hash_origem == file_hash for t in transacoes)


def estilizar_header(ws, row=1):
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font


def auto_largura(ws):
    for col in ws.columns:
        width = max(len("" if c.value is None else str(c.value)) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(width + 2, 45)


def construir_excel(transacoes: List[Transacao], revisoes: List[Revisao]) -> Path:
    if EXCEL_PATH.exists():
        wb = load_workbook(EXCEL_PATH)
        for name in list(wb.sheetnames):
            del wb[name]
    else:
        wb = Workbook()
        wb.remove(wb.active)

    base_headers = [
        "arquivo_origem","hash_origem","tipo","categoria","subcategoria","descricao","contraparte",
        "documento_numero","competencia","data_emissao","data_vencimento","data_caixa","valor",
        "moeda","observacoes","confianca","status","mes_fluxo"
    ]

    ws = wb.create_sheet("Base_Transacoes")
    ws.append(base_headers)
    for tx in transacoes:
        d = asdict(tx)
        ws.append([d[h] for h in base_headers])
    estilizar_header(ws)
    ws.freeze_panes = "A2"
    auto_largura(ws)
    for r in range(2, ws.max_row + 1):
        ws[f"M{r}"].number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'

    wsr = wb.create_sheet("Revisao")
    wsr.append(["arquivo_origem", "motivo", "trecho"])
    for item in revisoes:
        wsr.append([item.arquivo_origem, item.motivo, item.trecho])
    estilizar_header(wsr)
    wsr.freeze_panes = "A2"
    auto_largura(wsr)

    meses = janela_12_meses()
    categorias = ["Receita Operacional","Impostos Federais","Impostos Municipais","Taxas","Operacional","Administrativo","Pessoal"]

    wsf = wb.create_sheet("Fluxo_12M")
    wsf.append(["Categoria"] + [rotulo_mes(m) for m in meses] + ["Total 12M"])
    for categoria in categorias:
        row = [categoria]
        total = 0.0
        for mes in meses:
            valor = sum(tx.valor for tx in transacoes if tx.mes_fluxo == mes and tx.categoria == categoria)
            row.append(valor)
            total += valor
        row.append(total)
        wsf.append(row)
    wsf.append([])
    for label in ["Receitas", "Saídas", "Saldo Líquido"]:
        row = [label]
        total = 0.0
        for mes in meses:
            if label == "Receitas":
                valor = sum(tx.valor for tx in transacoes if tx.mes_fluxo == mes and tx.valor > 0)
            elif label == "Saídas":
                valor = sum(tx.valor for tx in transacoes if tx.mes_fluxo == mes and tx.valor < 0)
            else:
                valor = sum(tx.valor for tx in transacoes if tx.mes_fluxo == mes)
            row.append(valor)
            total += valor
        row.append(total)
        wsf.append(row)
    estilizar_header(wsf)
    wsf.freeze_panes = "A2"
    auto_largura(wsf)
    for r in range(2, wsf.max_row + 1):
        for c in range(2, wsf.max_column + 1):
            wsf.cell(r, c).number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'

    receitas = sum(tx.valor for tx in transacoes if tx.valor > 0)
    saidas = sum(abs(tx.valor) for tx in transacoes if tx.valor < 0)
    impostos = sum(abs(tx.valor) for tx in transacoes if tx.categoria in {"Impostos Federais", "Impostos Municipais", "Taxas"})
    saldo = receitas - saidas

    wsd = wb.create_sheet("Dashboard")
    wsd["A1"] = APP_TITLE
    wsd["A2"] = "Atualizado em"
    wsd["B2"] = datetime.now().strftime("%d/%m/%Y %H:%M")
    indicadores = [("Receitas", receitas), ("Saídas", -saidas), ("Saldo Líquido", saldo), ("Impostos", -impostos)]
    row = 4
    for titulo, valor in indicadores:
        wsd[f"A{row}"] = titulo
        wsd[f"B{row}"] = valor
        wsd[f"B{row}"].number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'
        row += 1
    wsd["A8"] = "Carga Tributária"
    wsd["B8"] = (impostos / receitas) if receitas else 0
    wsd["B8"].number_format = "0.00%"
    wsd["A9"] = "Margem Líquida"
    wsd["B9"] = (saldo / receitas) if receitas else 0
    wsd["B9"].number_format = "0.00%"
    wsd["A11"] = "Resumo mensal"
    wsd.append(["Mês", "Receitas", "Saídas", "Saldo"])
    estilizar_header(wsd, row=12)
    row = 13
    for mes in meses:
        rec = sum(tx.valor for tx in transacoes if tx.mes_fluxo == mes and tx.valor > 0)
        sai = sum(abs(tx.valor) for tx in transacoes if tx.mes_fluxo == mes and tx.valor < 0)
        wsd[f"A{row}"] = rotulo_mes(mes)
        wsd[f"B{row}"] = rec
        wsd[f"C{row}"] = sai
        wsd[f"D{row}"] = rec - sai
        for col in ("B", "C", "D"):
            wsd[f"{col}{row}"].number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'
        row += 1
    auto_largura(wsd)

    wb.save(EXCEL_PATH)
    return EXCEL_PATH


def importar_arquivos(uploaded_files) -> Tuple[int, int]:
    transacoes = carregar_transacoes()
    revisoes = carregar_revisao()
    novas = 0
    novas_revisoes = 0

    for arq in uploaded_files:
        raw = arq.getbuffer()
        file_hash = hash_bytes(raw)
        if ja_importado(file_hash, transacoes):
            continue
        destino = UPLOAD_DIR / arq.name
        destino.write_bytes(raw)
        texto = extrair_texto(destino)
        txs, revs = processar_documento(destino, texto, file_hash)
        transacoes.extend(txs)
        revisoes.extend(revs)
        novas += len(txs)
        novas_revisoes += len(revs)

    salvar_transacoes(transacoes)
    salvar_revisao(revisoes)
    construir_excel(transacoes, revisoes)
    return novas, novas_revisoes


def main():
    st.set_page_config(page_title=APP_TITLE, layout="centered")
    st.title(APP_TITLE)
    st.caption("Solte PDFs, DOCX ou imagens. O sistema lê, classifica e atualiza o Excel automaticamente.")

    arquivos = st.file_uploader(
        "Solte aqui seus arquivos",
        type=["pdf", "docx", "png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True
    )

    if st.button("Processar arquivos", use_container_width=True):
        if not arquivos:
            st.warning("Envie pelo menos um arquivo.")
        else:
            novas, novas_revisoes = importar_arquivos(arquivos)
            st.success("Confira seu Excel 😉")
            st.write(f"Novas transações: {novas}")
            if novas_revisoes:
                st.write(f"Itens em revisão: {novas_revisoes}")
            st.download_button(
                "Baixar Excel atualizado",
                data=EXCEL_PATH.read_bytes(),
                file_name=EXCEL_PATH.name,
                use_container_width=True,
            )

    st.divider()
    t = carregar_transacoes()
    r = carregar_revisao()
    c1, c2 = st.columns(2)
    c1.metric("Transações", len(t))
    c2.metric("Revisão", len(r))

    if EXCEL_PATH.exists():
        st.download_button(
            "Baixar último Excel",
            data=EXCEL_PATH.read_bytes(),
            file_name=EXCEL_PATH.name,
            use_container_width=True,
        )

    with st.expander("Como funciona"):
        st.markdown(
            "- interface simples, só upload\n"
            "- atualiza um Excel mestre conectado\n"
            "- mantém um fluxo de 12 meses automaticamente\n"
            "- cria abas: Base_Transacoes, Fluxo_12M, Dashboard e Revisao\n"
            "- evita duplicidade usando hash do arquivo"
        )

    with st.expander("Limitação atual"):
        st.markdown(
            "- imagens e PDFs escaneados sem texto podem ir para Revisao\n"
            "- o próximo upgrade é adicionar OCR e depois a OpenAI API"
        )


if __name__ == "__main__":
    main()
