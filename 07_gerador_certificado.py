"""MVP AV4: ingestão de planilhas padronizadas, SQLite, interface e relatório PDF.

Os relatórios gerados são demonstrativos e não substituem certificado metrológico oficial.
Requer Python 3.10+, openpyxl e reportlab.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import math
import re
import sys
import unicodedata
from pathlib import Path
from tkinter import Tk, filedialog, messagebox, simpledialog, ttk
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle


def recurso(nome: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / nome


def carregar_dominio():
    spec = importlib.util.spec_from_file_location("dominio_av3", recurso("04_classes.py"))
    if spec is None or spec.loader is None:
        raise RuntimeError("Não foi possível carregar o módulo de domínio da AV3.")
    modulo = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = modulo
    spec.loader.exec_module(modulo)
    return modulo


dom = carregar_dominio()
COLUNAS = [
    "codigo_evento", "tag", "denominacao", "fabricante", "codigo_origem",
    "tecnico", "matricula_tecnico", "solicitante", "setor_solicitante",
    "parametro", "valor_nominal_mm", "tolerancia_inferior_mm",
    "tolerancia_superior_mm", "medida_1_mm", "medida_2_mm", "origem_registro",
]


def texto_limpo(valor, campo, obrigatorio=True):
    if valor is None:
        valor = ""
    s = unicodedata.normalize("NFKC", str(valor))
    s = "".join(ch for ch in s if ch.isprintable())
    s = re.sub(r"\s+", " ", s).strip()
    if not s:
        if obrigatorio:
            raise ValueError(f"Campo obrigatório vazio: {campo}")
        return None
    return s


def numero(valor, campo, linha):
    if isinstance(valor, bool) or valor is None or str(valor).strip() == "":
        raise ValueError(f"Linha {linha}: número obrigatório ausente em {campo}.")
    if isinstance(valor, str):
        valor = valor.strip().replace(",", ".")
    try:
        n = float(valor)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Linha {linha}: {campo} não é numérico: {valor!r}.") from exc
    if not math.isfinite(n):
        raise ValueError(f"Linha {linha}: {campo} não é finito.")
    return n


def preparar_banco(caminho):
    b = dom.Banco(caminho)
    b.preparar()
    with b.conexao() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS lote_importacao (
            sha256 TEXT PRIMARY KEY, arquivo TEXT NOT NULL, importado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            linhas INTEGER NOT NULL)""")
    return b


def gerar_modelo(caminho):
    wb = Workbook()
    ws = wb.active
    ws.title = "Medicoes"
    ws.append(COLUNAS)
    ws.freeze_panes = "A2"
    ws.append(["DEMO-APROVADO", "DEMO-01", "Dispositivo de controle (demonstração)", "", "", "Técnico demonstrativo", "0001", "Metrologia demonstrativa", "Metrologia", "Dimensão A", 10, -0.05, 0.05, 10.02, 10.04, "Dado sintético para demonstração"])
    ws.append(["DEMO-REPROVADO", "DEMO-02", "Dispositivo de controle (demonstração)", "", "", "Técnico demonstrativo", "0001", "Metrologia demonstrativa", "Metrologia", "Dimensão B", 10, -0.05, 0.05, 10.06, 10.08, "Dado sintético para demonstração"])
    ws.auto_filter.ref = f"A1:P{ws.max_row}"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17324D")
    for col, width in enumerate([20, 14, 39, 18, 18, 26, 18, 28, 20, 20, 20, 25, 26, 18, 18, 36], 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)
    return caminho


def importar_planilha(arquivo, banco_path, identidade=None):
    arquivo = Path(arquivo)
    if arquivo.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Selecione uma planilha .xlsx ou .xlsm.")
    sha = identidade or hashlib.sha256(arquivo.read_bytes()).hexdigest()
    b = preparar_banco(banco_path)
    with b.conexao() as c:
        lote = c.execute("SELECT linhas FROM lote_importacao WHERE sha256=?", (sha,)).fetchone()
        if lote:
            return {"importadas": 0, "duplicadas": lote[0], "arquivo_repetido": True, "eventos": []}
    wb = load_workbook(arquivo, data_only=True, read_only=True)
    try:
        if "Medicoes" not in wb.sheetnames:
            raise ValueError("A planilha deve conter uma aba chamada 'Medicoes'. Gere ou consulte o modelo de entrada.")
        ws = wb["Medicoes"]
        cab = [texto_limpo(v, "cabeçalho", False) if v is not None else None for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        idx = {nome: cab.index(nome) for nome in COLUNAS if nome in cab}
        ausentes = [nome for nome in COLUNAS if nome not in idx]
        if ausentes:
            raise ValueError("Colunas ausentes na aba Medicoes: " + ", ".join(ausentes))
        registros = []
        for linha_n, vals in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not any(v is not None and str(v).strip() for v in vals):
                continue
            get = lambda nome: vals[idx[nome]] if idx[nome] < len(vals) else None
            r = {nome: get(nome) for nome in COLUNAS}
            for campo in ("codigo_evento", "tag", "denominacao", "tecnico", "solicitante", "parametro", "origem_registro"):
                r[campo] = texto_limpo(r[campo], campo)
            for campo in ("fabricante", "codigo_origem", "matricula_tecnico", "setor_solicitante"):
                r[campo] = texto_limpo(r[campo], campo, False)
            for campo in ("valor_nominal_mm", "tolerancia_inferior_mm", "tolerancia_superior_mm", "medida_1_mm", "medida_2_mm"):
                r[campo] = numero(r[campo], campo, linha_n)
            if r["tolerancia_inferior_mm"] > r["tolerancia_superior_mm"]:
                raise ValueError(f"Linha {linha_n}: tolerância inferior maior que a superior.")
            registros.append((linha_n, r))
    finally:
        wb.close()
    if not registros:
        raise ValueError("A planilha não contém linhas de medição.")
    eventos = []
    try:
        with b.conexao() as c:
            for linha_n, r in registros:
                def obter_id(sql, params, insert_sql, insert_params):
                    row = c.execute(sql, params).fetchone()
                    return row[0] if row else c.execute(insert_sql, insert_params).lastrowid
                ti = obter_id("SELECT id FROM tecnico_solicitante WHERE nome=? AND papel='TECNICO'", (r["tecnico"],),
                              "INSERT INTO tecnico_solicitante(nome,papel,matricula) VALUES(?,'TECNICO',?)", (r["tecnico"], r["matricula_tecnico"]))
                si = obter_id("SELECT id FROM tecnico_solicitante WHERE nome=? AND papel='SOLICITANTE'", (r["solicitante"],),
                              "INSERT INTO tecnico_solicitante(nome,papel,setor) VALUES(?,'SOLICITANTE',?)", (r["solicitante"], r["setor_solicitante"]))
                ei = obter_id("SELECT id FROM equipamento WHERE tag=?", (r["tag"],),
                              "INSERT INTO equipamento(tag,denominacao,fabricante,codigo_origem) VALUES(?,?,?,?)", (r["tag"], r["denominacao"], r["fabricante"], r["codigo_origem"]))
                vinculo = c.execute("SELECT equipamento_id, tecnico_id, solicitante_id FROM medicao WHERE codigo_evento=? LIMIT 1", (r["codigo_evento"],)).fetchone()
                if vinculo and tuple(vinculo) != (ei, ti, si):
                    raise ValueError(f"Linha {linha_n}: evento associado a outro equipamento ou responsável.")
                med = dom.Medicao(r["codigo_evento"], ei, ti, si, r["parametro"], r["valor_nominal_mm"],
                                  r["tolerancia_inferior_mm"], r["tolerancia_superior_mm"], r["medida_1_mm"],
                                  r["medida_2_mm"], r["origem_registro"])
                existing = c.execute("SELECT 1 FROM medicao WHERE codigo_evento=? AND parametro=?", (med.codigo_evento, med.parametro)).fetchone()
                if existing:
                    raise ValueError(f"Linha {linha_n}: evento/parâmetro já existe; carga interrompida para revisão, sem sobrescrever dados.")
                c.execute("""INSERT INTO medicao (codigo_evento,equipamento_id,tecnico_id,solicitante_id,parametro,
                    valor_nominal_mm,tolerancia_inferior_mm,tolerancia_superior_mm,medida_1_mm,medida_2_mm,
                    media_mm,erro_mm,status,origem_registro)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (med.codigo_evento,ei,ti,si,med.parametro,med.valor_nominal_mm,med.tolerancia_inferior_mm,
                     med.tolerancia_superior_mm,med.medida_1_mm,med.medida_2_mm,float(med.media),float(med.erro),
                     "PENDENTE",med.origem_registro))
                eventos.append(med.codigo_evento)
            c.execute("INSERT INTO lote_importacao(sha256,arquivo,linhas) VALUES(?,?,?)", (sha, arquivo.name, len(registros)))
    except Exception:
        raise
    return {"importadas": len(registros), "duplicadas": 0, "arquivo_repetido": False, "eventos": sorted(set(eventos))}


def gerar_certificado(banco_path, evento, destino):
    b = preparar_banco(banco_path)
    linhas = list(b.relatorio(evento))
    if not linhas:
        raise ValueError(f"Evento {evento!r} não encontrado no banco.")
    resultados = [m.resultado for m, *_ in linhas]
    status = "APROVADO" if all(x == "APROVADO" for x in resultados) else "REPROVADO"
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="Aviso", parent=styles["BodyText"], fontSize=8, leading=11, textColor=colors.HexColor("#536273")))
    styles.add(ParagraphStyle(name="TituloAzul", parent=styles["Title"], textColor=colors.HexColor("#17324D"), fontSize=18, leading=23))
    story = [Paragraph("RELATÓRIO DE RESULTADO DE CALIBRAÇÃO", styles["TituloAzul"]),
             Paragraph("Documento demonstrativo do MVP acadêmico · não é certificado oficial", styles["Aviso"]), Spacer(1, 7*mm)]
    m0, tag, tecnico, solicitante = linhas[0]
    story.append(Paragraph(f"<b>Evento:</b> {escape(m0.codigo_evento)} &nbsp;&nbsp; <b>Equipamento:</b> {escape(tag)}<br/>"
                           f"<b>Técnico:</b> {escape(tecnico)} &nbsp;&nbsp; <b>Solicitante:</b> {escape(solicitante)}<br/>"
                           f"<b>Resultado geral:</b> {status}", styles["BodyText"]))
    story.append(Spacer(1, 5*mm))
    data = [["Parâmetro", "Nominal (mm)", "Leituras (mm)", "Média", "Erro", "Faixa", "Resultado"]]
    for m, *_ in linhas:
        data.append([m.parametro, f"{m.valor_nominal_mm:.3f}", f"{m.medida_1_mm:.3f}; {m.medida_2_mm:.3f}",
                     f"{float(m.media):.3f}", f"{float(m.erro):+.3f}",
                     f"[{m.tolerancia_inferior_mm:+.3f}; {m.tolerancia_superior_mm:+.3f}]", m.resultado])
    tabela = Table(data, repeatRows=1, colWidths=[35*mm, 23*mm, 31*mm, 18*mm, 16*mm, 30*mm, 25*mm])
    tabela.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17324D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7.5),("LEADING",(0,0),(-1,-1),10),
        ("GRID",(0,0),(-1,-1),0.4,colors.HexColor("#CAD3DC")),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2F5F8")]),("LEFTPADDING",(0,0),(-1,-1),5),
        ("RIGHTPADDING",(0,0),(-1,-1),5),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6)]))
    story.extend([tabela, Spacer(1, 6*mm), Paragraph("Critério demonstrativo: erro = média das duas leituras - valor nominal. "
        "A aprovação exige erro dentro do intervalo inclusivo informado na entrada. A regra não considera incerteza, "
        "regras específicas de liberação industrial ou aprovação de responsável metrológico.", styles["Aviso"])])
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(destino), pagesize=A4, rightMargin=18*mm, leftMargin=18*mm, topMargin=18*mm, bottomMargin=18*mm,
                            title=f"Resultado {evento}", author="Projeto Aplicado I")
    doc.build(story)
    return status


def processar(arquivo, banco, saida, identidade=None):
    res = importar_planilha(arquivo, banco, identidade)
    pdfs = []
    for evento in res["eventos"]:
        caminho = Path(saida) / f"Resultado_{re.sub(r'[^A-Za-z0-9_.-]+','_',evento)}.pdf"
        status = gerar_certificado(banco, evento, caminho)
        pdfs.append((str(caminho), status))
    return res, pdfs


def processar_report(arquivo, banco, saida, evento, tag, tecnico, solicitante):
    """Converte as duas séries do relatório MMC da atividade para o modelo da AV3."""
    evento = texto_limpo(evento, "evento")
    tag = texto_limpo(tag, "TAG")
    tecnico = texto_limpo(tecnico, "técnico")
    solicitante = texto_limpo(solicitante, "solicitante")
    wb = load_workbook(arquivo, data_only=True, read_only=True)
    try:
        if "Report" not in wb.sheetnames:
            raise ValueError("A planilha precisa conter a aba Report.")
        ws = wb["Report"]
        cabecalho = [ws.cell(13, j).value for j in range(1, 7)]
        if cabecalho != ["Characteristic", "Actual", "Nominal", "Upper Tol", "Lower Tol", "Deviation"]:
            raise ValueError("Estrutura Report não reconhecida na linha 13.")
        pares = []
        for primeira in range(14, 28):
            segunda = primeira + 15
            a = [ws.cell(primeira, j).value for j in range(1, 7)]
            b = [ws.cell(segunda, j).value for j in range(1, 7)]
            if not a[0] or a[0] != b[0] or a[2:5] != b[2:5]:
                raise ValueError(f"Características ou tolerâncias divergentes nas linhas {primeira} e {segunda}.")
            pares.append([evento, tag, "Dispositivo de controle", None, None, tecnico, None,
                          solicitante, None, a[0], a[2], a[4], a[3], a[1], b[1],
                          f"{Path(arquivo).name}: Report!{primeira} e {segunda}"])
    finally:
        wb.close()
    with TemporaryDirectory() as temp:
        destino = Path(temp) / "convertido.xlsx"
        convertido = Workbook()
        ws = convertido.active
        ws.title = "Medicoes"
        ws.append(COLUNAS)
        for linha in pares:
            ws.append(linha)
        convertido.save(destino)
        convertido.close()
        identificacao = json.dumps([evento, tag, tecnico, solicitante], ensure_ascii=False).encode("utf-8")
        identidade = hashlib.sha256(Path(arquivo).read_bytes() + b"\0" + identificacao).hexdigest()
        return processar(destino, banco, saida, identidade)


def interface():
    root = Tk()
    root.title("Schulz | MVP acadêmico de calibração")
    root.geometry("650x315")
    root.minsize(600, 300)
    frame = ttk.Frame(root, padding=22)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="Ingestão e resultado de calibração", font=("Segoe UI", 16, "bold")).pack(anchor="w")
    ttk.Label(frame, text="Selecione uma planilha da UC (Report) ou no formato Medicoes. O banco e os relatórios serão salvos junto à planilha.", wraplength=580).pack(anchor="w", pady=(8,18))
    def abrir():
        arq = filedialog.askopenfilename(filetypes=[("Planilhas Excel", "*.xlsx *.xlsm")])
        if not arq: return
        base = Path(arq).parent
        try:
            verificar = load_workbook(arq, read_only=True, data_only=True)
            is_report = "Report" in verificar.sheetnames and "Medicoes" not in verificar.sheetnames
            verificar.close()
            if is_report:
                respostas = []
                for rotulo in ("Código do evento", "TAG do dispositivo", "Nome do técnico", "Solicitante"):
                    valor = simpledialog.askstring("Dados do evento", rotulo + ":", parent=root)
                    if valor is None:
                        return
                    respostas.append(valor)
                res, pdfs = processar_report(arq, base / "schulz_calibracao.sqlite", base / "Resultados_MVP", *respostas)
            else:
                res, pdfs = processar(arq, base / "schulz_calibracao.sqlite", base / "Resultados_MVP")
            msg = f"Linhas importadas: {res['importadas']}\nArquivo já processado: {'sim' if res['arquivo_repetido'] else 'não'}\nRelatórios gerados: {len(pdfs)}"
            if pdfs: msg += "\n\n" + "\n".join(f"{Path(p).name}: {s}" for p,s in pdfs)
            messagebox.showinfo("Processamento concluído", msg)
        except Exception as exc:
            messagebox.showerror("Não foi possível processar", str(exc))
    ttk.Button(frame, text="Selecionar planilha e processar", command=abrir).pack(anchor="w", pady=5)
    ttk.Label(frame, text="A regra de classificação é demonstrativa. Revise os dados e o resultado antes de qualquer uso operacional.", wraplength=580, foreground="#536273").pack(anchor="w", side="bottom")
    root.mainloop()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--modelo", type=Path, help="Cria uma planilha modelo com dados sintéticos.")
    parser.add_argument("--importar", type=Path, help="Importa planilha padronizada .xlsx/.xlsm.")
    parser.add_argument("--banco", type=Path, help="Caminho do banco SQLite.")
    parser.add_argument("--saida", type=Path, help="Pasta dos relatórios gerados.")
    args = parser.parse_args(argv)
    if args.modelo:
        print(gerar_modelo(args.modelo))
        return 0
    if args.importar:
        banco = args.banco or args.importar.with_name("schulz_calibracao.sqlite")
        saida = args.saida or args.importar.parent / "Resultados_MVP"
        res, pdfs = processar(args.importar, banco, saida)
        print(json.dumps({"importacao":res,"relatorios":[{"arquivo":p,"resultado":s} for p,s in pdfs]}, ensure_ascii=False, indent=2))
        return 0
    interface()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
