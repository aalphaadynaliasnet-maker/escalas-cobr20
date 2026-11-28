import streamlit as st
import pandas as pd
import re, io, os, base64, warnings, openpyxl, pdfplumber
from datetime import datetime, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from fpdf import FPDF

warnings.filterwarnings("ignore")
st.set_page_config(page_title="Escalas ORV CP - by Luís Maia", page_icon="🚄", layout="wide")

FERIADOS = {
    "2026-01-01","2026-04-03","2026-04-05","2026-04-25","2026-05-01","2026-06-04","2026-06-10","2026-07-04","2026-08-15","2026-10-05","2026-11-01","2026-12-01","2026-12-08","2026-12-25",
    "2027-01-01","2027-03-26","2027-03-28","2027-04-25","2027-05-01","2027-05-27","2027-06-10","2027-07-04","2027-08-15","2027-10-05","2027-11-01","2027-12-01","2027-12-08","2027-12-25",
    "2028-01-01","2028-04-14","2028-04-16","2028-04-25","2028-05-01","2028-06-10","2028-06-15","2028-07-04","2028-08-15","2028-10-05","2028-11-01","2028-12-01","2028-12-08","2028-12-25",
    "2029-01-01","2029-03-30","2029-04-01","2029-04-25","2029-05-01","2029-05-31","2029-06-10","2029-07-04","2029-08-15","2029-10-05","2029-11-01","2029-12-01","2029-12-08","2029-12-25"
}

DEPOSITOS_CP = {
    "COB": "COIMBRA B",
    "PCA": "PORTO CAMPANHÃ",
    "ENT": "ENTRONCAMENTO",
    "LSA": "LISBOA SANTA APOLÓNIA",
    "LRO": "LISBOA ROSSIO",
    "FAR": "FARO",
    "REG": "RÉGUA",
}

def hora_para_min(h_str):
    m = re.match(r'^(\d{1,2}):(\d{2})', str(h_str).strip())
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None

def min_para_hora(mins):
    mins = int(round(mins)) % (24 * 60)
    return f"{mins // 60:02d}:{mins % 60:02d}"

def fmt_hm(mins, com_sinal=False):
    s = "-" if mins < 0 else ("+" if com_sinal and mins > 0 else "")
    m = abs(int(round(mins)))
    return f"{s}{m//60:02d}h{m%60:02d}m"

def _tamanho_regra(tuplo):
    tamanho, pv, mins = tuplo
    return tamanho

def expandir(regra):
    pares = set()
    for b in str(regra).split():
        m = re.match(r'^([0-9\.]+)([NVFS]*)$', b)
        if not m:
            continue
        dt, tt = m.groups()
        tipos = list(tt) if tt else ['N', 'V', 'F', 'S']
        if '..' in dt:
            ini, fim = map(int, dt.split('..'))
            dias = range(ini, fim + 1)
        else:
            dias = [int(dt)]
        for d in dias:
            for t in tipos:
                pares.add((d, t))
    return pares

def extrair_marchas_livro_ip_cp(pdf_obj):
    encontrados = {}
    for pag in pdf_obj.pages:
        tabelas = pag.extract_tables() or []
        for tab in tabelas:
            if not tab or len(tab) < 4:
                continue
            idx_cab = -1
            cols_cb = {}
            for r_i, row in enumerate(tab[:6]):
                for c_i, cell in enumerate(row):
                    txt = str(cell or "").strip()
                    m = re.match(r'^(\d{3,5})(?:/\d)?$', txt)
                    if m:
                        cols_cb[c_i] = m.group(1)
                if len(cols_cb) >= 2:
                    idx_cab = r_i
                    break
            if idx_cab == -1:
                continue
            for c_i, num_cb in cols_cb.items():
                pontos = []
                for row in tab[idx_cab + 1:]:
                    if len(row) <= c_i:
                        continue
                    est = re.sub(r'\s+', ' ', str(row[0] or "")).strip()
                    val = str(row[c_i] or "").strip()
                    horas = re.findall(r'\b([0-2]?\d:[0-5]\d)\b', val)
                    if horas and est and not est.isdigit():
                        pontos.append((est, horas[0], horas[-1]))
                if len(pontos) >= 2 and num_cb not in encontrados:
                    p_ini = pontos[0]
                    p_fim = pontos[-1]
                    encontrados[num_cb] = {
                        "Origem": p_ini[0][:12],
                        "Partida": p_ini[1],
                        "Destino": p_fim[0][:12],
                        "Chegada": p_fim[2]
                    }
    return encontrados

@st.cache_data(show_spinner=False)
def carregar_base_comboios():
    base = {}
    if os.path.exists("comboios.csv"):
        try:
            df = pd.read_csv("comboios.csv", sep=";", dtype=str).fillna("")
            for _, row in df.iterrows():
                cb = str(row["Comboio"]).strip()
                if cb:
                    base[cb] = {
                        "Origem": row["Origem"].strip(),
                        "Partida": row["Partida"].strip(),
                        "Destino": row["Destino"].strip(),
                        "Chegada": row["Chegada"].strip()
                    }
        except Exception:
            pass
    if os.path.isdir("horarios"):
        for fich in os.listdir("horarios"):
            if fich.lower().endswith(".pdf"):
                try:
                    with pdfplumber.open(os.path.join("horarios", fich)) as pdf:
                        base.update(extrair_marchas_livro_ip_cp(pdf))
                except Exception:
                    pass
    return base

def extrair_horarios_de_pdf_cp(uploaded_pdf):
    with pdfplumber.open(io.BytesIO(uploaded_pdf.read())) as pdf:
        return extrair_marchas_livro_ip_cp(pdf)

def eh_local_sede(local_str, sede_up):
    loc = str(local_str or "").strip().upper()
    nome_dep = DEPOSITOS_CP.get(sede_up, sede_up).upper()
    return (
        not loc
        or loc == sede_up
        or loc in nome_dep
        or (sede_up == "COB" and ("COIMBRA" in loc or loc == "COI"))
        or (sede_up == "PCA" and ("PORTO" in loc or loc == "PTG"))
        or (sede_up in ("LSA", "LRO") and ("LISBOA" in loc or loc in ("LSA", "LRO", "ORI")))
    )

def processar_linhas_brutas(linhas, sede="COB"):
    dados, os_atual, dias_atual = [], None, ""
    col_os, col_dias, col_lapr, col_hapr, col_serv, col_lret, col_hret, col_pnt, col_reps, col_repf, col_obs = 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10
    lixo = (
        "EM VIGOR", "ALTERAÇÃO", "CATEGORIA", "DEPÓSITO",
        "Planeamento", "Versão electrónica", "F.500.02", "Revisão e Venda",
        "Regime de frequência", "alterações nas circulações", "Ordem de Serviço/Regime", "dem de Serviço"
    )
    sede_up = str(sede or "COB").strip().upper()
    for r in linhas:
        r_raw = [str(c) if c is not None else "" for c in r]
        r = [re.sub(r'\s+', ' ', c).strip() for c in r_raw]
        if not any(r) or any(p in " ".join(r) for p in lixo):
            continue

        if any("Dias da Semana" in c for c in r):
            for idx, txt in enumerate(r):
                if txt == "OS": col_os = idx
                elif "Dias da Semana" in txt: col_dias = idx
                elif "Designação" in txt: col_serv = idx
                elif "PNT" in txt: col_pnt = idx
                elif txt == "REP":
                    col_reps = idx
                    col_repf = idx + 1
            col_lapr, col_hapr = col_dias + 1, col_dias + 2
            col_lret, col_hret = max(0, col_pnt - 2), max(0, col_pnt - 1)
            if "REP" not in r:
                col_reps, col_repf = col_pnt + 1, col_pnt + 2
            col_obs = col_repf + 1
            continue

        if "S" in r and "F" in r and ("Local" in r or "Hora" in r):
            locais_idx = [i for i, t in enumerate(r) if t == "Local"]
            horas_idx = [i for i, t in enumerate(r) if t == "Hora"]
            if len(locais_idx) >= 2:
                col_lapr, col_lret = locais_idx[0], locais_idx[1]
            elif len(locais_idx) == 1 and locais_idx[0] > col_serv:
                col_lret = locais_idx[0]
            if len(horas_idx) >= 2:
                col_hapr, col_hret = horas_idx[0], horas_idx[1]
            elif len(horas_idx) == 1 and horas_idx[0] > col_serv:
                col_hret = horas_idx[0]

            for idx, txt in enumerate(r):
                if txt == "S" and idx > col_pnt:
                    col_reps = idx
                elif txt == "F" and idx > col_reps:
                    col_repf = idx
                    col_obs = idx + 1
            continue

        if len(r) <= col_pnt:
            continue
        c_os = r[col_os]
        if c_os.replace(".0", "").isdigit() and 1 <= int(float(c_os)) <= 365:
            os_atual = int(float(c_os))
        c_dias = r[col_dias]
        if c_dias and "Dias" not in c_dias:
            dias_atual = c_dias

        if os_atual:
            serv = r[col_serv] if len(r) > col_serv else ""
            lapr = r[col_lapr] if len(r) > col_lapr else ""
            hapr = r[col_hapr] if len(r) > col_hapr else ""
            lret = r[col_lret] if len(r) > col_lret else ""
            hret = r[col_hret] if len(r) > col_hret else ""
            pnt = r[col_pnt] if len(r) > col_pnt else ""
            reps = r[col_reps] if len(r) > col_reps else ""
            repf = r[col_repf] if len(r) > col_repf else ""

            if not re.match(r'^[A-Za-zÀ-ÿ\s\-\.]{2,20}$', lret):
                for idx_busc in range(col_serv + 1, col_pnt):
                    cand = r[idx_busc].strip()
                    if re.match(r'^[A-Z]{3}$', cand):
                        lret = cand
                        break

            obs_partes = [c for c in r[col_repf + 1:] if c] if len(r) > col_repf + 1 else []
            obs = " ".join(obs_partes).strip()

            lret_up = lret.strip().upper()
            na_sede = eh_local_sede(lret_up, sede_up)

            tem_x_sede = reps.upper() == "X"
            tem_x_fora = repf.upper() == "X"
            tem_x_extra = any(r[i].upper() == "X" for i in range(col_pnt + 1, len(r))) or obs.upper() == "X" or obs.upper().startswith("X ")

            if obs.upper() == "X" or obs.upper().startswith("X "):
                obs = "" if obs.upper() == "X" else obs[2:].strip()

            if tem_x_sede or tem_x_fora or tem_x_extra:
                if lret_up and not na_sede and re.match(r'^[A-Z]{3}$', lret_up):
                    reps, repf = "", "X"
def calcular_indicadores_dia(dados, max_os):
    regras_os = {os_n: [] for os_n in range(1, max_os + 1)}
    for os_n in range(1, max_os + 1):
        for x in [k for k in dados if k["OS"] == os_n]:
            reg = x["Dias_Efet"]
            if not reg:
                continue
            serv_txt = x["Serv"].upper()
            estado = "DESCANSO" if "DESCANSO" in serv_txt else ("SUPRA" if "SUPRA" in serv_txt else "SERVICOS")
            regras_os[os_n].append((expandir(reg), estado))
    contagem = {d: {"SERVICOS": 0, "SUPRA": 0, "DESCANSO": 0} for d in range(1, 8)}
    for d in range(1, 8):
        for os_n in range(1, max_os + 1):
            estado_encontrado = "DESCANSO"
            for pv, est in regras_os[os_n]:
                if (d, 'N') in pv:
                    estado_encontrado = est
                    break
            contagem[d][estado_encontrado] += 1
    return contagem


def comboios(txt):
    limpo = re.sub(r'\(.*?\)', '', str(txt))
    limpo = re.sub(r'\b\d{2}/\d{2}/\d{4}\b', '', limpo)
    return set(re.findall(r'\b\d{3,5}\b', limpo))


def limpar_latin1(txt):
    return str(txt).replace("•", "-").replace("→", "->").encode("latin-1", "replace").decode("latin-1")


def auditar_linha_editada(serv_txt, base_cb, sede="COB"):
    cbs = re.findall(r'\b\d{3,5}\b', re.sub(r'\(.*?\)', '', serv_txt))
    cbs_conhecidos = [c for c in cbs if c in base_cb]
    cbs_desconhecidos = [c for c in cbs if c not in base_cb]
    alertas = []
    if cbs_desconhecidos:
        alertas.append(f"⚠ Sem horário no comboios.csv: {', '.join(cbs_desconhecidos)}")
    loc_apr, hora_apr, loc_ret, hora_ret, pnt_str = sede, "", sede, "", ""
    if cbs_conhecidos:
        primeiro, ultimo = base_cb[cbs_conhecidos[0]], base_cb[cbs_conhecidos[-1]]
        loc_apr, loc_ret = primeiro["Origem"], ultimo["Destino"]
        m_p, m_c = hora_para_min(primeiro["Partida"]), hora_para_min(ultimo["Chegada"])
        if m_p is not None and m_c is not None:
            ini_j = (m_p - 10) % (24 * 60)
            fim_j = (m_c + 10) % (24 * 60)
            hora_apr, hora_ret = min_para_hora(ini_j), min_para_hora(fim_j)
            dur = (fim_j - ini_j) if fim_j >= ini_j else ((24 * 60 - ini_j) + fim_j)
            pnt_str = f"{dur // 60:02d}:{dur % 60:02d}"
            if dur < 6 * 60:
                alertas.append(f"🔴 PNT abaixo do mínimo (06h00): {fmt_hm(dur)}")
            elif dur > 9 * 60:
                alertas.append(f"🔴 PNT acima do máximo (09h00): {fmt_hm(dur)}")
    if "(TR)" in serv_txt.upper():
        partes = re.split(r'\(TR\)', serv_txt, flags=re.IGNORECASE)
        if len(partes) >= 2:
            c_antes = re.findall(r'\b\d{3,5}\b', partes[0])
            c_depois = re.findall(r'\b\d{3,5}\b', partes[1])
            if c_antes and c_depois and c_antes[-1] in base_cb and c_depois[0] in base_cb:
                h_cheg_antes = hora_para_min(base_cb[c_antes[-1]]["Chegada"])
                h_part_depois = hora_para_min(base_cb[c_depois[0]]["Partida"])
                if h_cheg_antes is not None and h_part_depois is not None:
                    tr_mins = (h_part_depois - h_cheg_antes) if h_part_depois >= h_cheg_antes else ((24 * 60 - h_cheg_antes) + h_part_depois)
                    if tr_mins < 45:
                        alertas.append(f"🔴 Falta de (TR): {tr_mins}m (Mínimo obrigatório: 45m)")
                    else:
                        alertas.append(f"🟢 (TR) Válida: {tr_mins}m (>= 45m)")
    return loc_apr, hora_apr, loc_ret, hora_ret, pnt_str, alertas


def dias_ativos_linha(regra_dias):
    pares = expandir(regra_dias)
    if pares:
        return sorted(set(d for d, _ in pares))
    dias = set()
    for token in re.findall(r'\d+(?:\.\.\d+)?', str(regra_dias)):
        if '..' in token:
            a, b = map(int, token.split('..'))
            dias.update(range(a, b + 1))
        else:
            dias.add(int(token))
    return sorted(d for d in dias if 1 <= d <= 7)


def auditar_rotacao_bidirecional(linhas_marcadas, escala_completa, sede="COB"):
    alertas = []
    sede_up = str(sede or "COB").strip().upper()
    nomes_dia = {1: "Dom", 2: "2ªf", 3: "3ªf", 4: "4ªf", 5: "5ªf", 6: "6ªf", 7: "Sáb"}
    max_os = obter_total_os(escala_completa)
    escala_sim = [dict(x) for x in escala_completa]
    for m in linhas_marcadas:
        for item in escala_sim:
            if int(item["OS"]) == int(m["OS"]) and str(item["Dias"]).strip() == str(m["Dias"]).strip():
                item.update(m)
    for atual in linhas_marcadas:
        os_atual = int(atual["OS"])
        os_ant = max_os if os_atual == 1 else os_atual - 1
        os_seg = 1 if os_atual == max_os else os_atual + 1
        m_apr_atual = hora_para_min(atual["HoraApr"])
        m_ret_atual = hora_para_min(atual["HoraRet"])
        dias_hoje = dias_ativos_linha(atual["Dias"]) or [0]
        for d_hoje in dias_hoje:
            d_ontem = 7 if d_hoje == 1 else (d_hoje - 1 if d_hoje > 1 else 0)
            d_amanha = 1 if d_hoje == 7 else (d_hoje + 1 if d_hoje > 0 else 0)
            tag_dia = f" ({nomes_dia[d_hoje]})" if d_hoje in nomes_dia else ""
            if m_apr_atual is not None:
                for cand_ant in [x for x in escala_sim if int(x["OS"]) == os_ant]:
                    if "DESCANSO" in str(cand_ant.get("Serv", "")).upper():
                        continue
                    dias_cand_ant = dias_ativos_linha(cand_ant.get("Dias_Efet") or cand_ant.get("Dias", ""))
                    if d_ontem != 0 and dias_cand_ant and d_ontem not in dias_cand_ant:
                        continue
                    m_ret_ant = hora_para_min(cand_ant.get("HoraRet", ""))
                    if m_ret_ant is None:
                        continue
                    desc_entrada = (m_apr_atual - m_ret_ant) if m_apr_atual > m_ret_ant else ((24 * 60 - m_ret_ant) + m_apr_atual)
                    loc_rep_ant = cand_ant.get("LocalRet") or atual.get("LocalApr") or sede_up
                    em_sede_ent = eh_local_sede(loc_rep_ant, sede_up)
                    min_ent = 14 * 60 if em_sede_ent else 9 * 60
                    lbl_ent = "Sede 14h00" if em_sede_ent else "Fora 09h00"
                    if desc_entrada < min_ent:
                        alertas.append(f"🔴 [ENTRADA{tag_dia}] OS {os_ant:03d} → OS {os_atual:03d} ({loc_rep_ant}): Repouso insuficiente de {fmt_hm(desc_entrada)} [Mín. {lbl_ent}]")
                    else:
                        alertas.append(f"🟢 [ENTRADA{tag_dia}] OS {os_ant:03d} → OS {os_atual:03d} ({loc_rep_ant}): Repouso válido de {fmt_hm(desc_entrada)} [>= {lbl_ent}]")
            if m_ret_atual is not None:
                for cand_seg in [x for x in escala_sim if int(x["OS"]) == os_seg]:
                    if "DESCANSO" in str(cand_seg.get("Serv", "")).upper():
                        continue
                    dias_cand_seg = dias_ativos_linha(cand_seg.get("Dias_Efet") or cand_seg.get("Dias", ""))
                    if d_amanha != 0 and dias_cand_seg and d_amanha not in dias_cand_seg:
                        continue
                    m_apr_seg = hora_para_min(cand_seg.get("HoraApr", ""))
                    if m_apr_seg is None:
                        continue
                    desc_saida = (m_apr_seg - m_ret_atual) if m_apr_seg > m_ret_atual else ((24 * 60 - m_ret_atual) + m_apr_seg)
                    loc_rep_sai = atual.get("LocalRet") or sede_up
                    em_sede_sai = eh_local_sede(loc_rep_sai, sede_up)
                    min_sai = 14 * 60 if em_sede_sai else 9 * 60
                    lbl_sai = "Sede 14h00" if em_sede_sai else "Fora 09h00"
                    if desc_saida < min_sai:
                        alertas.append(f"🔴 [SAÍDA{tag_dia}] OS {os_atual:03d} → OS {os_seg:03d} ({loc_rep_sai}): Repouso insuficiente de {fmt_hm(desc_saida)} [Mín. {lbl_sai}]")
                    else:
                        alertas.append(f"🟢 [SAÍDA{tag_dia}] OS {os_atual:03d} → OS {os_seg:03d} ({loc_rep_sai}): Repouso válido de {fmt_hm(desc_saida)} [>= {lbl_sai}]")
    return alertas


class PDFComAssinatura(FPDF):
    def __init__(self, titulo_escala="COBR20", *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.titulo_escala = titulo_escala

    def header(self):
        self.set_font("Helvetica", "B", 38)
        self.set_text_color(242, 244, 247)
        with self.rotation(30, x=148, y=105):
            self.text(85, 115, limpar_latin1("by Luís Maia"))
        self.set_text_color(20, 20, 20)

    def footer(self):
        self.set_y(-11)
        self.set_font("Helvetica", "I", 8.5)
        self.set_text_color(110, 110, 110)
        self.cell(0, 6, limpar_latin1(f"Escala {self.titulo_escala} | by Luís Maia | Página {self.page_no()}/{{nb}}"), align="C")


def gerar_pdf_nativo(lista_os_alt, lista_cb_mov, lista_rep_alt, balanco_rows, dist_rows, sem_rows, titulo_esc="COBR20", so_os=False):
    pdf = PDFComAssinatura(titulo_escala=titulo_esc, orientation="L", unit="mm", format="A4")
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    def titulo_sec(txt):
        pdf.set_font("Helvetica", "B", 12)
        pdf.set_text_color(31, 78, 120)
        pdf.cell(0, 8, limpar_latin1(txt), new_x="LMARGIN", new_y="NEXT")
        pdf.set_text_color(20, 20, 20)

    def cabecalho_tabela(cols, largs):
        pdf.set_fill_color(31, 78, 120)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8.5)
        for c, w in zip(cols, largs):
            pdf.cell(w, 7, limpar_latin1(c), border=1, align="C", fill=True)
        pdf.ln()
        pdf.set_text_color(20, 20, 20)

    titulo_sec(f"Resumo de OS Alteradas - Escala {titulo_esc}" if so_os else f"Comparação Completa - Escala {titulo_esc}")
    pdf.ln(1)
    titulo_sec("1. Alterações por Ordem de Serviço (OS)")
    l_os = (20, 46, 105, 105)
    cabecalho_tabela(["OS", "Tipo de Alteração", "Escala Anterior", "Escala Nova (Negrito)"], l_os)
