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
                    est = re.sub(r'\s+', ' ', str(row or "")).strip()
                    val = str(row[c_i] or "").strip()
                    horas = re.findall(r'\b([0-2]?\d:[0-5]\d)\b', val)
                    if horas and est and not est.isdigit():
                        pontos.append((est, horas, horas[-1]))
                if len(pontos) >= 2 and num_cb not in encontrados:
                    p_ini = pontos
                    p_fim = pontos[-1]
                    encontrados[num_cb] = {
                        "Origem": p_ini[:12],
                        "Partida": p_ini,
                        "Destino": p_fim[:12],
                        "Chegada": p_fim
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
def _eh_hora_valida(txt):
    return bool(re.match(r'^\d{1,2}:\d{2}$', str(txt or "").strip()))


def _parsear_unica_linha(r, os_atual, dias_atual, sede_up, lado_pdf=None):
    lixo = (
        "EM VIGOR", "ALTERAÇÃO", "CATEGORIA", "DEPÓSITO",
        "Planeamento", "Versão electrónica", "F.500.02",
        "Revisão e Venda", "Local", "Hora", "Dias da Semana",
        "Designação", "Ret. Prevista", "Ordem de Serviço"
    )
    r = [re.sub(r'\s+', ' ', str(c)).strip() if c is not None else "" for c in r]
    if not any(r) or any(p in " ".join(r) for p in lixo):
        return None, os_atual, dias_atual

    c_os = r[0].replace(".0", "")
    if c_os.isdigit() and 1 <= int(c_os) <= 365:
        os_atual = int(c_os)

    if not os_atual:
        return None, os_atual, dias_atual

    c_dias = r[1] if len(r) > 1 else ""
    if c_dias and "Dias" not in c_dias:
        dias_atual = c_dias

    r_sem_ast = [c for c in r[2:] if c != "*"]
    indices_horas = [i for i, val in enumerate(r_sem_ast) if _eh_hora_valida(val)]

    lapr, hapr, serv, lret, hret, pnt = "", "", "", "", "", ""
    reps_txt, repf_txt = "", ""

    if len(indices_horas) >= 3:
        idx_hapr, idx_hret, idx_pnt = indices_horas[0], indices_horas[-2], indices_horas[-1]
        hapr = r_sem_ast[idx_hapr]
        lapr = r_sem_ast[idx_hapr - 1] if idx_hapr > 0 else ""
        serv = " ".join(x for x in r_sem_ast[idx_hapr + 1 : idx_hret - 1] if x).strip()
        lret = r_sem_ast[idx_hret - 1] if idx_hret - 1 > idx_hapr else ""
        hret = r_sem_ast[idx_hret]
        pnt = r_sem_ast[idx_pnt]
        resto_dir = r_sem_ast[idx_pnt + 1 :]

    elif len(indices_horas) == 2:
        i0, i1 = indices_horas[0], indices_horas[1]
        meio = " ".join(x for x in r_sem_ast[i0 + 1 : i1] if x).strip()
        if len(meio) >= 4:
            lapr = r_sem_ast[i0 - 1] if i0 > 0 else ""
            hapr = r_sem_ast[i0]
            serv = meio
            pnt = r_sem_ast[i1]
        else:
            serv = " ".join(x for x in r_sem_ast[: max(0, i0 - 1)] if x).strip()
            lret = r_sem_ast[i0 - 1] if i0 > 0 else ""
            hret = r_sem_ast[i0]
            pnt = r_sem_ast[i1]
        resto_dir = r_sem_ast[i1 + 1 :]

    elif len(indices_horas) == 1:
        i0 = indices_horas[0]
        if any("SUPRA" in x.upper() for x in r_sem_ast[:i0]):
            serv = "SUPRA"
            pnt = r_sem_ast[i0]
            resto_dir = r_sem_ast[i0 + 1 :]
        else:
            texto_antes = " ".join(x for x in r_sem_ast[: max(0, i0 - 1)] if x).strip()
            loc_cand = r_sem_ast[i0 - 1] if i0 > 0 else ""
            if texto_antes:
                serv = texto_antes
                lret = loc_cand
                hret = r_sem_ast[i0]
                resto_dir = r_sem_ast[i0 + 1 :]
            else:
                lapr = loc_cand
                hapr = r_sem_ast[i0]
                serv = " ".join(x for x in r_sem_ast[i0 + 1 :] if x).strip()
                resto_dir = []
    else:
        serv = " ".join(x for x in r_sem_ast if x and x.upper() != "X").strip()
        resto_dir = [x for x in r_sem_ast if x.upper() == "X"]

    obs_partes = []
    if lado_pdf in ("S", "F"):
        reps_txt = "X" if lado_pdf == "S" else ""
        repf_txt = "X" if lado_pdf == "F" else ""
        obs_partes = [x for x in resto_dir if x.upper() != "X"]
    else:
        if len(resto_dir) >= 2 and (resto_dir[0].upper() == "X" or resto_dir[1].upper() == "X"):
            reps_txt = resto_dir[0]
            repf_txt = resto_dir[1]
            obs_partes = resto_dir[2:]
        elif len(resto_dir) == 1 and resto_dir[0].upper() == "X":
            if eh_local_sede(lret, sede_up):
                reps_txt = "X"
            else:
                repf_txt = "X"
        else:
            obs_partes = [x for x in resto_dir if x.upper() != "X"]

    obs = " ".join(obs_partes).strip()
    eh_desc_ou_supra = ("DESCANSO" in serv.upper() or "SUPRA" in serv.upper())
    na_sede = eh_local_sede(lret, sede_up)

    rep_s_ok = (not eh_desc_ou_supra) and (reps_txt.strip().upper() == "X")
    # Se o PDF tem X explícito na coluna F e existe um local de retirada fora da sede, garante True
    rep_f_ok = (not eh_desc_ou_supra) and (repf_txt.strip().upper() == "X") and (not na_sede)

    if c_dias or serv or pnt or hret:
        return {
            "OS": os_atual, "Dias": c_dias, "Dias_Efet": dias_atual,
            "LocalApr": lapr, "HoraApr": hapr, "Serv": serv,
            "LocalRet": lret, "HoraRet": hret, "PNT": pnt,
            "RepSede": rep_s_ok, "RepFora": rep_f_ok, "Obs": obs
        }, os_atual, dias_atual

    return None, os_atual, dias_atual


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
            # Remove a coluna fantasma do asterisco azul '*' que o pdfplumber cria antes de Ret. Prevista
            r_limpo = [c for c in r if c != "*"]
            # Ajusta índices após remover o '*'
            serv = r_limpo[4] if len(r_limpo) > 4 else ""
            lapr = r_limpo[2] if len(r_limpo) > 2 else ""
            hapr = r_limpo[3] if len(r_limpo) > 3 else ""

            # Procura a assinatura da direita para a esquerda: PNT (HH:MM) e opcionalmente HoraRet (HH:MM) + LocalRet
            lret, hret, pnt, reps, repf, obs = "", "", "", "", "", ""
            cauda = r_limpo[5:] if len(r_limpo) > 5 else []

            # Identifica todos os horários HH:MM na cauda (HoraRet e PNT)
            idx_horas = [i for i, val in enumerate(cauda) if re.match(r'^\d{1,2}:\d{2}$', val)]

            if len(idx_horas) >= 2:
                # Tem HoraRet (primeiro HH:MM) e PNT (segundo HH:MM)
                i_hret, i_pnt = idx_horas[0], idx_horas[1]
                hret = cauda[i_hret]
                pnt = cauda[i_pnt]
                if i_hret > 0:
                    lret = cauda[i_hret - 1]
                resto_dir = cauda[i_pnt + 1:]
            elif len(idx_horas) == 1:
                i_h = idx_horas[0]
                if "SUPRA" in serv.upper() or "DESCANSO" in serv.upper() or hapr:
                    # É PNT (ex: SUPRA 08:00, ou turno que tem HoraApr mas não tem HoraRet como OS 17 dia 7)
                    pnt = cauda[i_h]
                    if i_h > 0 and cauda[i_h - 1].upper() != "X":
                        lret = cauda[i_h - 1]
                else:
                    # É sub-linha de madrugada sem HoraApr (ex: 16830 FFO -> FFO 00:17): o horário é HoraRet!
                    hret = cauda[i_h]
                    if i_h > 0 and cauda[i_h - 1].upper() != "X":
                        lret = cauda[i_h - 1]
                resto_dir = cauda[i_h + 1:]
            else:
                resto_dir = cauda

            # Analisa o que sobrou à direita do PNT (cruzes X e Obs)
            obs_list = []
            tem_x = False
            for val in resto_dir:
                if val.upper() == "X":
                    tem_x = True
                else:
                    obs_list.append(val)
            obs = " ".join(obs_list).strip()

            serv_up = serv.upper()
            if "SUPRA" in serv_up or "DESCANSO" in serv_up:
                reps, repf = "", ""
            elif tem_x:
                lret_up = lret.strip().upper()
                nome_dep_sede = DEPOSITOS_CP.get(sede_up, sede_up).upper()
                # Se não tem LocalRet nem HoraRet (ex: OS 17 dia 7, OS 37, OS 41, OS 98), o PDF marca F (Fora)
                if not lret_up and not hret:
                    eh_na_sede = False
                else:
                    eh_na_sede = (
                        not lret_up
                        or lret_up == sede_up
                        or lret_up in nome_dep_sede
                        or (sede_up == "COB" and "COIMBRA" in lret_up)
                        or (sede_up == "PCA" and "PORTO" in lret_up)
                        or (sede_up in ("LSA", "LRO") and "LISBOA" in lret_up)
                    )
                reps = "X" if eh_na_sede else ""
                repf = "" if eh_na_sede else "X"


            if c_dias or serv or pnt:
                dados.append({
                    "OS": os_atual, "Dias": c_dias, "Dias_Efet": dias_atual,
                    "LocalApr": lapr, "HoraApr": hapr, "Serv": serv,
                    "LocalRet": lret, "HoraRet": hret, "PNT": pnt,
                    "RepSede": reps == "X", "RepFora": repf == "X", "Obs": obs
                })
    return dados


def identificar_deposito(texto, sede_sigla):
    t_up = texto.upper()
    for sigla, nome_cid in DEPOSITOS_CP.items():
        if nome_cid in t_up:
            return nome_cid
    return DEPOSITOS_CP.get(sede_sigla, sede_sigla)


def ler_ficheiro_carregado(uploaded_file):
    nome, bytes_data = uploaded_file.name.lower(), uploaded_file.read()
    meta = {"Escala": "ORV CP", "Deposito": "NACIONAL", "Sede": "COB"}

    if nome.endswith(".pdf"):
        dados_pdf = []
        os_atual, dias_atual = None, ""
        with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
            txt1 = pdf.pages[0].extract_text() or ""
            m_esc = re.search(r'\b([A-Z]{3}R\d{2})\b', txt1)
            if m_esc:
                meta["Escala"] = m_esc.group(1)
                meta["Sede"] = m_esc.group(1)[:3]
            meta["Deposito"] = identificar_deposito(txt1, meta["Sede"])
            sede_up = meta["Sede"].strip().upper()

            for pagina in pdf.pages:
                palavras = pagina.extract_words() or []
                x_s, x_f = None, None
                for w in palavras:
                    t = w["text"].strip()
                    if t == "S" and w["top"] < 180 and w["x0"] > 450:
                        x_s = (w["x0"] + w["x1"]) / 2.0
                    elif t == "F" and w["top"] < 180 and w["x0"] > 450:
                        x_f = (w["x0"] + w["x1"]) / 2.0

                cruzes_pag = []
                if x_s is not None and x_f is not None:
                    meio_sf = (x_s + x_f) / 2.0
                    for w in palavras:
                        if w["text"].strip().upper() == "X" and (x_s - 18) <= w["x0"] <= (x_f + 18) and w["top"] > 120:
                            cx = (w["x0"] + w["x1"]) / 2.0
                            cy = (w["top"] + w["bottom"]) / 2.0
                            cruzes_pag.append((cy, "S" if cx <= meio_sf else "F"))

                tabelas_obj = pagina.find_tables() or []
                for tab_obj in tabelas_obj:
                    linhas_texto = tab_obj.extract()
                    rows_com_y = []
                    for row_obj, r_txt in zip(tab_obj.rows, linhas_texto):
                        _, y_top, _, y_bot = row_obj.bbox
                        rows_com_y.append([y_top, y_bot, r_txt, None])

                    for cy, lado in cruzes_pag:
                        melhor_idx = None
                        melhor_dist = 999.0
                        for idx_r, (yt, yb, r_txt, _) in enumerate(rows_com_y):
                            if (yt - 3.0) <= cy <= (yb + 3.0):
                                dist = abs(cy - (yt + yb) / 2.0)
                                if dist < melhor_dist:
                                    melhor_dist = dist
                                    melhor_idx = idx_r
                        if melhor_idx is not None:
                            rows_com_y[melhor_idx][3] = lado

                    for _, _, r_txt, lado_encontrado in rows_com_y:
                        item, os_atual, dias_atual = _parsear_unica_linha(
                            r_txt, os_atual, dias_atual, sede_up, lado_pdf=lado_encontrado
                        )
                        if item:
                            dados_pdf.append(item)

        return dados_pdf, meta

    wb = openpyxl.load_workbook(io.BytesIO(bytes_data), data_only=True)
    for sheet in wb.sheetnames:
        linhas = [["" if c is None else str(c).strip() for c in r] for r in wb[sheet].iter_rows(values_only=True)]
        txt_topo = " ".join(" ".join(l) for l in linhas[:4])
        m_esc = re.search(r'\b([A-Z]{3}R\d{2})\b', txt_topo)
        if m_esc:
            meta["Escala"] = m_esc.group(1)
            meta["Sede"] = m_esc.group(1)[:3]
        meta["Deposito"] = identificar_deposito(txt_topo, meta["Sede"])
        if any(any("Dias da Semana" in c for c in l) for l in linhas):
            return processar_linhas_brutas(linhas, sede=meta["Sede"]), meta
    return [], meta


def obter_total_os(dados):
    return max([x["OS"] for x in dados], default=120)

def contar_repousos_escala(dados, max_os):
    # Conta quantas OS distintas têm Repouso Fora da Sede (X na coluna F)
    return len(set(x["OS"] for x in dados if x["RepFora"] and 1 <= x["OS"] <= max_os))

def calcular_semanas_detalhado(dados, data_ini_str, max_os):
    regras_os = {os_n: [] for os_n in range(1, max_os + 1)}
    for os_n in range(1, max_os + 1):
        por_regra = {}
        for x in [k for k in dados if k.get("OS") == os_n]:
            reg = str(x.get("Dias_Efet", "")).strip()
            if not reg:
                continue
            serv_u = str(x.get("Serv", "")).upper()
            m_pnt = re.match(r'^(\d{1,2}):(\d{2})', str(x.get("PNT", "")).strip())
            mins_linha = int(m_pnt.group(1)) * 60 + int(m_pnt.group(2)) if m_pnt else 0
            if mins_linha == 0 and "SUPRA" in serv_u:
                mins_linha = 480
            por_regra[reg] = por_regra.get(reg, 0) + mins_linha

        lista_regras = []
        for reg, mins in por_regra.items():
            pv = expandir(reg)
            if pv:
                lista_regras.append((len(pv), pv, mins))
        lista_regras.sort(key=_tamanho_regra)
        regras_os[os_n] = [(pv, mins) for _, pv, mins in lista_regras]

    base = datetime.strptime(data_ini_str, "%Y-%m-%d").date()
    if base.weekday() != 6:
        base = base - timedelta(days=(base.weekday() + 1) % 7)

    lista_semanas = []
    for sem in range(max_os):
        mins_sem = 0
        for d in range(7):
            dia_abs = sem * 7 + d
            dt = base + timedelta(days=dia_abs)
            de = 1 if dt.weekday() == 6 else dt.weekday() + 2
            tp = (
                'F' if dt.strftime("%Y-%m-%d") in FERIADOS else (
                    'V' if (dt + timedelta(days=1)).strftime("%Y-%m-%d") in FERIADOS else (
                        'S' if (dt - timedelta(days=1)).strftime("%Y-%m-%d") in FERIADOS else 'N'
                    )
                )
            )
            os_do_dia = (dia_abs % max_os) + 1
            for pv, mins in regras_os[os_do_dia]:
                if (de, tp) in pv:
                    mins_sem += mins
                    break
        lista_semanas.append(mins_sem)
    return lista_semanas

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
        primeiro, ultimo = base_cb[cbs_conhecidos], base_cb[cbs_conhecidos[-1]]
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
            c_antes = re.findall(r'\b\d{3,5}\b', partes)
            c_depois = re.findall(r'\b\d{3,5}\b', partes)
            if c_antes and c_depois and c_antes[-1] in base_cb and c_depois in base_cb:
                h_cheg_antes = hora_para_min(base_cb[c_antes[-1]]["Chegada"])
                h_part_depois = hora_para_min(base_cb[c_depois]["Partida"])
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
        dias_hoje = dias_ativos_linha(atual["Dias"]) or list((0,))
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
    w_os0, w_os1, w_os2, w_os3 = 20, 46, 105, 105
    cabecalho_tabela(["OS", "Tipo de Alteração", "Escala Anterior", "Escala Nova (Negrito)"], (w_os0, w_os1, w_os2, w_os3))
    for os_str, tp, ta, tn, cor_rgb in lista_os_alt:
        linhas_max = max(ta.count("\n") + 1, tn.count("\n") + 1, 1)
        alt_linha = max(7, linhas_max * 4.5)
        if pdf.get_y() + alt_linha > 192:
            pdf.add_page()
            cabecalho_tabela(["OS", "Tipo de Alteração", "Escala Anterior", "Escala Nova (Negrito)"], (w_os0, w_os1, w_os2, w_os3))
        y_ini = pdf.get_y()
        pdf.set_fill_color(*cor_rgb)
        pdf.set_font("Helvetica", "B", 8)
        pdf.cell(w_os0, alt_linha, limpar_latin1(os_str), border=1, align="C", fill=True)
        pdf.cell(w_os1, alt_linha, limpar_latin1(tp), border=1, align="C", fill=True)
        x_ta = pdf.get_x()
        pdf.set_font("Helvetica", "", 7.5)
        pdf.multi_cell(w_os2, alt_linha / linhas_max, limpar_latin1(ta), border=1, fill=True)
        pdf.set_xy(x_ta + w_os2, y_ini)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.multi_cell(w_os3, alt_linha / linhas_max, limpar_latin1(tn), border=1, fill=True)
        pdf.set_y(y_ini + alt_linha)

    if so_os:
        return bytes(pdf.output())

    pdf.add_page()
    titulo_sec("2. Mobilidade de Comboios entre OS")
    l_cb = (24, 46, 50, 50, 53, 53)
    cabecalho_tabela(["Comboio", "Movimento", "Saiu das OS", "Entrou nas OS", "OS Antes", "OS Agora"], l_cb)
    for cb, mv, saiu, entrou, oa, on, cor_rgb in lista_cb_mov:
        pdf.set_fill_color(*cor_rgb)
        pdf.set_font("Helvetica", "B", 8)
        for val, w, al in zip((cb, mv, saiu, entrou, oa, on), l_cb, ("C", "C", "L", "L", "L", "L")):
            pdf.cell(w, 6.5, limpar_latin1(val), border=1, align=al, fill=True)
        pdf.ln()

    pdf.ln(5)
    titulo_sec("3. Alterações nos Repousos Fora da Sede (REP F)")
    l_rep = (22, 54, 100, 100)
    cabecalho_tabela(["OS", "Situação Repouso", "Repousos Antes", "Repousos Agora"], l_rep)
    for os_s, st_r, ra, rn, cor_rgb in lista_rep_alt:
        pdf.set_fill_color(*cor_rgb)
        pdf.set_font("Helvetica", "B", 8)
        for val, w, al in zip((os_s, st_r, ra, rn), l_rep, ("C", "C", "L", "L")):
            pdf.cell(w, 6.5, limpar_latin1(val), border=1, align=al, fill=True)
        pdf.ln()

    pdf.ln(5)
    titulo_sec("4. Balanço Final: Ganhos vs Perdas")
    wb0, wb1, wb2 = 115, 45, 116
    cabecalho_tabela(["Indicador", "Antes -> Agora", "Impacto / Saldo"], (wb0, wb1, wb2))
    for ind, qtd, obs, cor_rgb in balanco_rows:
        pdf.set_fill_color(*cor_rgb)
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.cell(wb0, 7, limpar_latin1(ind), border=1, fill=True)
        pdf.cell(wb1, 7, limpar_latin1(qtd), border=1, align="C", fill=True)
        pdf.cell(wb2, 7, limpar_latin1(obs), border=1, fill=True)
        pdf.ln()

    pdf.add_page()
    titulo_sec("5. Distribuição Diária da Escala (Serviços, SUPRA e Descanso)")
    l_dist = (48, 52, 36, 52, 44, 44)
    cabecalho_tabela(["Dia da Semana", "Serviços (Ant -> Nov)", "Dif.", "SUPRA (Ant -> Nov)", "Descanso", "Total OS"], l_dist)
    for c0, c1, c2, c3, c4, c5, cor_rgb in dist_rows:
        pdf.set_fill_color(*cor_rgb)
        pdf.set_font("Helvetica", "B", 8.5)
        for val, w, al in zip((c0, c1, c2, c3, c4, c5), l_dist, ("L", "C", "C", "C", "C", "C")):
            pdf.cell(w, 7, limpar_latin1(val), border=1, align=al, fill=True)
        pdf.ln()

        pdf.ln(5)
    titulo_sec("6. Horas Semanais e Cômputo a cada 12 Semanas (Rotação Dom -> Sáb)")
    l_sem = (34, 42, 52, 48, 48, 52)
    cabecalho_tabela(["Semana", "Início (Dom)", "OS da Semana", "Horas Anterior", "Horas Nova", "Diferença (Nova-Ant)"], l_sem)
    for c0, c1, c2, c3, c4, c5, eh_bloco in sem_rows:
        if eh_bloco:
            pdf.set_fill_color(255, 235, 156)
            pdf.set_font("Helvetica", "B", 8)
        else:
            pdf.set_fill_color(250, 250, 250)
            pdf.set_font("Helvetica", "", 8)
        for val, w in zip((c0, c1, c2, c3, c4, c5), l_sem):
            pdf.cell(w, 6, limpar_latin1(val), border=1, align="C", fill=True)
        pdf.ln()
    return bytes(pdf.output())
def gerar_pdf_impacto_simulacao(linhas_comp, resumo_infracoes, titulo_esc="COBR20"):
    pdf = PDFComAssinatura(titulo_escala=titulo_esc, orientation="L", unit="mm", format="A4")
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(31, 78, 120)
    pdf.cell(0, 8, limpar_latin1(f"Relatório de Impacto de Simulação - Escala {titulo_esc}"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 7, limpar_latin1("1. Auditoria de Regras (Repouso Sede 14h | Fora 9h | TR 45m | PNT 6h-9h)"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(20, 20, 20)
    for inf in resumo_infracoes:
        pdf.multi_cell(0, 6, limpar_latin1(f"- {inf}"))
    pdf.ln(3)
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(31, 78, 120)
    pdf.cell(0, 7, limpar_latin1("2. Linhas Simuladas"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(20, 20, 20)
    for os_s, orig_t, edit_t in linhas_comp:
        pdf.multi_cell(0, 6, limpar_latin1(f"{os_s}: {edit_t}"))
    return bytes(pdf.output())
    
    data_inicio_orig = "31/05/2020"
    m_dt_orig = re.search(r'EM VIGOR DESDE[^\d]*(\d{2}/\d{2}/\d{4})', txt_p1)
    if m_dt_orig:
        data_inicio_orig = m_dt_orig.group(1)

    sede_conv = cod_esc[:3] if len(cod_esc) >= 3 else "COB"
    nome_deposito = identificar_deposito(txt_p1, sede_conv)

    ws.append(["EM VIGOR DESDE", "CATEGORIA", "", f"{num_alt} EM VIGOR A PARTIR DE:", "", "ESCALA", "DEPÓSITO DE REVISÃO", "", "", "", ""])
    ws.append([data_inicio_orig, "Operador de Revisão e Venda", "", data_vigor, "", cod_esc, nome_deposito, "", "", "", ""])
    ws.append([""] * 11)
    ws.append(["OS", "Dias da Semana", "Apresentação", "", "Designação dos Serviços", "Ret. Prevista", "", "PNT", "REP", "", "Obs"])
    ws.append(["", "", "Local", "Hora", "", "Local", "Hora", "", "S", "F", ""])

    # Alturas proporcionais para os cabeçalhos ficarem limpos e legíveis
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 8
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 18

    for r_idx in (1, 4, 5):
        for c_idx in range(1, 12):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill, cell.font, cell.alignment, cell.border = verde_cp, fonte_branca, centro, borda_fina
    for c_idx in range(1, 12):
        cell = ws.cell(row=2, column=c_idx)
        cell.font, cell.alignment, cell.border = fonte_bold, centro, borda_fina

    for rng in ("C1:E1", "C2:E2", "G1:K1", "G2:K2", "A4:A5", "B4:B5", "C4:D4", "E4:E5", "F4:G4", "H4:H5", "I4:J4", "K4:K5"):
        ws.merge_cells(rng)

    sede_conv = cod_esc[:3] if len(cod_esc) >= 3 else "COB"
    dados_extraidos = processar_linhas_brutas(todas_linhas, sede=sede_conv)
    os_encontradas, os_atual, inicio_os_row = set(), None, None

    for item in dados_extraidos:
        os_num = item["OS"]
        if os_num != os_atual:
            if os_atual and inicio_os_row and ws.max_row > inicio_os_row:
                ws.merge_cells(start_row=inicio_os_row, start_column=1, end_row=ws.max_row, end_column=1)
            os_atual = os_num
            os_encontradas.add(os_atual)
            col_os_val = os_atual
            inicio_os_row = ws.max_row + 1
        else:
            col_os_val = ""

        serv_up = item["Serv"].upper()
        if "SUPRA" in serv_up or "DESCANSO" in serv_up:
            rep_s_val, rep_f_val = "", ""
        else:
            rep_s_val = "X" if item["RepSede"] else ""
            rep_f_val = "X" if item["RepFora"] else ""
            horas_item = {h[:5] for h in (item["HoraApr"], item["HoraRet"], item["PNT"]) if h}
            if horas_item and (rep_s_val or rep_f_val):
                for idx_m, (h_pdf, lado_pdf) in enumerate(mapa_sf_exato):
                    if horas_item.intersection(h[:5] for h in h_pdf):
                        rep_s_val = "X" if lado_pdf == "S" else ""
                        rep_f_val = "X" if lado_pdf == "F" else ""
                        mapa_sf_exato.pop(idx_m)
                        break

        linha_11 = [
            col_os_val, item["Dias"], item["LocalApr"], item["HoraApr"],
            item["Serv"], item["LocalRet"], item["HoraRet"], item["PNT"],
            rep_s_val, rep_f_val, item["Obs"]
        ]

        ws.append(linha_11)
        row_num = ws.max_row
        for c_idx in range(1, 12):
            cell = ws.cell(row=row_num, column=c_idx)
            cell.border = borda_fina
            cell.font = fonte_bold if c_idx == 1 else fonte_norm
            cell.alignment = esq if c_idx in (5, 11) else centro

    if os_atual and inicio_os_row and ws.max_row > inicio_os_row:
        ws.merge_cells(start_row=inicio_os_row, start_column=1, end_row=ws.max_row, end_column=1)

    larguras = (6, 16, 10, 8, 42, 10, 8, 8, 5, 5, 22)
    for idx_col, larg in enumerate(larguras, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx_col)].width = larg

    tot_esp = max(os_encontradas, default=120)
    em_falta = sorted(set(range(1, tot_esp + 1)) - os_encontradas)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), len(os_encontradas), tot_esp, em_falta
    
   def converter_pdf_para_excel_validado(uploaded_pdf):
    bytes_data = uploaded_pdf.read()
    todas_linhas = []
    data_vigor, num_alt, cod_esc = "22/11/2026", "ALTERAÇÃO", "ORV_CP"
    mapa_sf_exato = []

    with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
        txt_p1 = pdf.pages[0].extract_text() or ""
        m_dt = re.search(r'\b(\d{2}/\d{2}/\d{4})\b', txt_p1)
        if m_dt: data_vigor = m_dt.group(1)
        m_al = re.search(r'(\d+ª\s+ALTERAÇÃO)', txt_p1)
        if m_al: num_alt = m_al.group(1)
        m_es = re.search(r'\b([A-Z]{3}R\d{2})\b', txt_p1)
        if m_es: cod_esc = m_es.group(1)

        for pag in pdf.pages:
            palavras = pag.extract_words() or []
            cab_s = [w for w in palavras if w["text"].strip() == "S" and w["x0"] > 450 and w["top"] < 200]
            cab_f = [w for w in palavras if w["text"].strip() == "F" and w["x0"] > 450 and w["top"] < 200]

            if cab_s and cab_f:
                x_s = (cab_s[0]["x0"] + cab_s[0]["x1"]) / 2.0
                x_f = (cab_f[0]["x0"] + cab_f[0]["x1"]) / 2.0
                limite_sf = (x_s + x_f) / 2.0
                y_ini = max(cab_s[0]["bottom"], cab_f[0]["bottom"])

                xs_pag = [w for w in palavras if w["text"].strip().upper() == "X" and (x_s - 20) <= w["x0"] <= (x_f + 20) and w["top"] > y_ini]
                for w_x in xs_pag:
                    cy = (w_x["top"] + w_x["bottom"]) / 2.0
                    cx = (w_x["x0"] + w_x["x1"]) / 2.0
                    lado = "S" if cx <= limite_sf else "F"
                    horas_linha = [
                        w["text"].strip() for w in palavras
                        if abs(((w["top"] + w["bottom"]) / 2.0) - cy) < 5 and re.match(r'^\d{1,2}:\d{2}', w["text"].strip())
                    ]
                    mapa_sf_exato.append((tuple(horas_linha), lado))

            for tabela in pag.extract_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines"}):
                todas_linhas.extend(tabela)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = cod_esc
    verde_cp = PatternFill("solid", fgColor="1B4F3E")
    fonte_branca = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    fonte_bold = Font(name="Calibri", size=9, bold=True, color="000000")
    fonte_norm = Font(name="Calibri", size=9, bold=False, color="000000")
    borda_fina = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    esq = Alignment(horizontal="left", vertical="center", wrap_text=True)

    data_inicio_orig = "31/05/2020"
    m_dt_orig = re.search(r'EM VIGOR DESDE[^\d]*(\d{2}/\d{2}/\d{4})', txt_p1)
    if m_dt_orig:
        data_inicio_orig = m_dt_orig.group(1)

    sede_conv = cod_esc[:3] if len(cod_esc) >= 3 else "COB"
    nome_deposito = identificar_deposito(txt_p1, sede_conv)

    ws.append(["EM VIGOR DESDE", "CATEGORIA", "", f"{num_alt} EM VIGOR A PARTIR DE:", "", "ESCALA", "DEPÓSITO DE REVISÃO", "", "", "", ""])
    ws.append([data_inicio_orig, "Operador de Revisão e Venda", "", data_vigor, "", cod_esc, nome_deposito, "", "", "", ""])
    ws.append([""] * 11)
    ws.append(["OS", "Dias da Semana", "Apresentação", "", "Designação dos Serviços", "Ret. Prevista", "", "PNT", "REP", "", "Obs"])
    ws.append(["", "", "Local", "Hora", "", "Local", "Hora", "", "S", "F", ""])

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 8
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 18

    for r_idx in (1, 4, 5):
        for c_idx in range(1, 12):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill, cell.font, cell.alignment, cell.border = verde_cp, fonte_branca, centro, borda_fina
    for c_idx in range(1, 12):
        cell = ws.cell(row=2, column=c_idx)
        cell.font, cell.alignment, cell.border = fonte_bold, centro, borda_fina

    for rng in ("C1:E1", "C2:E2", "G1:K1", "G2:K2", "A4:A5", "B4:B5", "C4:D4", "E4:E5", "F4:G4", "H4:H5", "I4:J4", "K4:K5"):
        ws.merge_cells(rng)

    dados_extraidos = processar_linhas_brutas(todas_linhas, sede=sede_conv)
    os_encontradas, os_atual, inicio_os_row = set(), None, None

    for item in dados_extraidos:
        os_num = item["OS"]
        if os_num != os_atual:
            if os_atual and inicio_os_row and ws.max_row > inicio_os_row:
                ws.merge_cells(start_row=inicio_os_row, start_column=1, end_row=ws.max_row, end_column=1)
            os_atual = os_num
            os_encontradas.add(os_atual)
            col_os_val = os_atual
            inicio_os_row = ws.max_row + 1
        else:
            col_os_val = ""

        serv_up = item["Serv"].upper()
        if "SUPRA" in serv_up or "DESCANSO" in serv_up:
            rep_s_val, rep_f_val = "", ""
        else:
            rep_s_val = "X" if item["RepSede"] else ""
            rep_f_val = "X" if item["RepFora"] else ""
            horas_item = {h[:5] for h in (item["HoraApr"], item["HoraRet"], item["PNT"]) if h}
            if horas_item and (rep_s_val or rep_f_val):
                for idx_m, (h_pdf, lado_pdf) in enumerate(mapa_sf_exato):
                    if horas_item.intersection(h[:5] for h in h_pdf):
                        rep_s_val = "X" if lado_pdf == "S" else ""
                        rep_f_val = "X" if lado_pdf == "F" else ""
                        mapa_sf_exato.pop(idx_m)
                        break

        linha_11 = [
            col_os_val, item["Dias"], item["LocalApr"], item["HoraApr"],
            item["Serv"], item["LocalRet"], item["HoraRet"], item["PNT"],
            rep_s_val, rep_f_val, item["Obs"]
        ]

        ws.append(linha_11)
        row_num = ws.max_row
        for c_idx in range(1, 12):
            cell = ws.cell(row=row_num, column=c_idx)
            cell.border = borda_fina
            cell.font = fonte_bold if c_idx == 1 else fonte_norm
            cell.alignment = esq if c_idx in (5, 11) else centro

    if os_atual and inicio_os_row and ws.max_row > inicio_os_row:
        ws.merge_cells(start_row=inicio_os_row, start_column=1, end_row=ws.max_row, end_column=1)

    larguras = (6, 16, 10, 8, 42, 10, 8, 8, 5, 5, 22)
    for idx_col, larg in enumerate(larguras, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx_col)].width = larg

    tot_esp = max(os_encontradas, default=120)
    em_falta = sorted(set(range(1, tot_esp + 1)) - os_encontradas)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), len(os_encontradas), tot_esp, em_falta 


def aplicar_visual_cp(img_path="alfa-pendular-wext3_856.jpg"):
    bg_css = ""
    try:
        with open(img_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
            bg_css = f"background-image: linear-gradient(120deg, rgba(0, 55, 30, 0.80), rgba(15, 23, 42, 0.70)), url('data:image/jpeg;base64,{b64}');"
    except Exception:
        bg_css = "background: linear-gradient(120deg, #006837, #0F172A);"
    st.markdown(f"""
        <style>
        .hero-cp {{ {bg_css} background-size: cover; background-position: center 65%; padding: 28px 24px; border-radius: 16px; color: white; margin-bottom: 18px; box-shadow: 0 8px 20px rgba(0,0,0,0.15); }}
        .hero-cp h1 {{ color: #FFFFFF !important; margin: 0; font-size: 1.9rem; }}
        .hero-cp p {{ color: #E2E8F0 !important; margin: 6px 0 0 0; font-size: 0.95rem; }}
        div[data-testid="stMetric"] {{ background-color: #FFFFFF; border-left: 5px solid #006837; padding: 12px 14px; border-radius: 10px; box-shadow: 0 2px 6px rgba(0,0,0,0.05); }}
        </style>
        <div class="hero-cp">
            <h1>Escalas ORV CP</h1>
            <p>Gestão, Comparação e Simulação Nacional de Escalas &bull; <b>by Luís Maia</b></p>
        </div>
    """, unsafe_allow_html=True)


def verificar_acesso():
    if st.session_state.get("autenticado"):
        return True
    st.markdown("### 🔒 Acesso Reservado")
    senha_digitada = st.text_input("Insere a palavra-passe de acesso:", type="password")
    if st.button("Entrar", type="primary"):
        senha_correta = st.secrets.get("SENHA_APP", "COBR20")
        if senha_digitada == senha_correta:
            st.session_state["autenticado"] = True
            st.rerun()
        else:
            st.error("❌ Palavra-passe incorreta.")
    return False


def _pares_repouso_fora(linhas_os):
    pares = set()
    for x in linhas_os:
        if x.get("RepFora"):
            loc = str(x.get("LocalRet") or "").strip().upper()
            for d, tp in expandir(x.get("Dias_Efet", "")):
                pares.add((d, tp, loc))
    return pares


def processar_comparacao_mobile(d_ant, d_nov, data_ini_str, titulo_esc="COBR20"):
    max_os = max(obter_total_os(d_ant), obter_total_os(d_nov))
    sems_ant = calcular_semanas_detalhado(d_ant, data_ini_str, max_os)
    sems_nov = calcular_semanas_detalhado(d_nov, data_ini_str, max_os)
    c_ant, c_nov, os_alt, os_gan, os_sup, rep_alt = {}, {}, 0, 0, 0, []
    lista_os_alt, lista_cb_mov, lista_rep_alt = [], [], []
    for os_n in range(1, max_os + 1):
        sa, sn = [x for x in d_ant if x["OS"] == os_n], [x for x in d_nov if x["OS"] == os_n]
        ta = "\n".join(f"- [{x['Dias']}] {x['Serv']} ({x['PNT'][:5]}){' [REP FORA: '+x['LocalRet']+']' if x['RepFora'] else ''}" for x in sa if x["Dias"] or x["Serv"])
        tn = "\n".join(f"- [{x['Dias']}] {x['Serv']} ({x['PNT'][:5]}){' [REP FORA: '+x['LocalRet']+']' if x['RepFora'] else ''}" for x in sn if x["Dias"] or x["Serv"])
        rep_a = sorted(set(f"{x['Dias_Efet']} ({x['LocalRet']})" for x in sa if x["RepFora"]))
        rep_n = sorted(set(f"{x['Dias_Efet']} ({x['LocalRet']})" for x in sn if x["RepFora"]))
        pares_rep_a = _pares_repouso_fora(sa)
        pares_rep_n = _pares_repouso_fora(sn)
        if pares_rep_a != pares_rep_n:
            rep_alt.append((os_n, rep_a, rep_n, pares_rep_a, pares_rep_n))
        for x in sa:
            for cb in comboios(x["Serv"]): c_ant.setdefault(cb, set()).add(os_n)
        for x in sn:
            for cb in comboios(x["Serv"]): c_nov.setdefault(cb, set()).add(os_n)
        if ta != tn:
            os_alt += 1
            if "SUPRA" not in ta and "SUPRA" in tn: tp, cor, os_sup = "PASSOU A SUPRA", (255, 235, 156), os_sup + 1
            elif "SUPRA" in ta and "SUPRA" not in tn: tp, cor, os_gan = "GANHOU SERVIÇO", (198, 239, 206), os_gan + 1
            else: tp, cor = "AJUSTE HORÁRIO / COMBOIO", (217, 225, 242)
            lista_os_alt.append((f"OS {os_n:03d}", tp, ta, tn, cor))

    cb_nov, cb_sup, cb_trf = 0, 0, 0
    for cb in sorted(set(c_ant) | set(c_nov), key=int):
        oa, on = sorted(c_ant.get(cb, set())), sorted(c_nov.get(cb, set()))
        if oa != on:
            saiu = ", ".join(f"OS {x}" for x in sorted(set(oa)-set(on))) or "-"
            entrou = ", ".join(f"OS {x}" for x in sorted(set(on)-set(oa))) or "-"
            if not oa: mv, cor, cb_nov = "NOVO NA ESCALA", (198, 239, 206), cb_nov + 1
            elif not on: mv, cor, cb_sup = "SUPRIMIDO", (255, 199, 206), cb_sup + 1
            else: mv, cor, cb_trf = "TRANSFERIDO", (255, 235, 156), cb_trf + 1
            lista_cb_mov.append((cb, mv, saiu, entrou, ", ".join(f"OS {x}" for x in oa) or "-", ", ".join(f"OS {x}" for x in on) or "-", cor))

    for os_n, ra, rn, pa, pn in rep_alt:
        if len(pn) > len(pa) and pa.issubset(pn):
            st_r, cor = "GANHOU REPOUSO", (198, 239, 206)
        elif len(pn) < len(pa) and pn.issubset(pa):
            st_r, cor = "PERDEU REPOUSO", (255, 199, 206)
        else:
            st_r, cor = "ALTEROU REP FORA", (217, 225, 242)
        lista_rep_alt.append((
            f"OS {os_n:03d}",
            st_r,
            ", ".join(ra) if ra else "Sem rep. fora",
            ", ".join(rn) if rn else "Sem rep. fora",
            cor
        ))

    m_ant, m_nov = sum(sems_ant) / float(max_os), sum(sems_nov) / float(max_os)
    rep_tot_ant, rep_tot_nov = contar_repousos_escala(d_ant, max_os), contar_repousos_escala(d_nov, max_os)
    dif_rep, dm, scb, sos = rep_tot_nov - rep_tot_ant, m_nov - m_ant, cb_nov - cb_sup, os_gan - os_sup
    txt_rep = f"GANHOU {dif_rep} repouso(s) (+{dif_rep})" if dif_rep > 0 else (f"PERDEU {abs(dif_rep)} repouso(s) ({dif_rep})" if dif_rep < 0 else "Manteve repousos (0)")
    cor_rep = (198, 239, 206) if dif_rep > 0 else ((255, 199, 206) if dif_rep < 0 else (217, 225, 242))

    balanco_rows = [
        ("Total de Repousos Fora da Sede (REP F)", f"{rep_tot_ant} -> {rep_tot_nov}", txt_rep, cor_rep),
        ("Carga Horária Média Semanal", f"{fmt_hm(m_ant)} -> {fmt_hm(m_nov)}", f"Diferença semanal: {fmt_hm(dm, True)}", (217, 225, 242)),
        ("Comboios distintos na Escala", f"{len(c_ant)} -> {len(c_nov)}", f"Novos: +{cb_nov} | Suprimidos: -{cb_sup} | Transf.: {cb_trf}", (245, 245, 245)),
        ("SALDO LÍQUIDO DE COMBOIOS", f"{scb:+d}", "Ganho/Perda líquida de circulações", (198, 239, 206) if scb>0 else ((255, 199, 206) if scb<0 else (217, 225, 242))),
        ("Total de OS alteradas", f"{os_alt} / {max_os}", f"Ganharam serviço: +{os_gan} | Passaram a SUPRA: -{os_sup}", (217, 225, 242)),
        ("SALDO LÍQUIDO DE OS COM SERVIÇO", f"{sos:+d}", "Balanço entre OS ganhas e SUPRA", (198, 239, 206) if sos>0 else ((255, 199, 206) if sos<0 else (217, 225, 242))),
    ]

    ind_ant, ind_nov = calcular_indicadores_dia(d_ant, max_os), calcular_indicadores_dia(d_nov, max_os)
    nomes_dias = ("Domingo", "Segunda-feira", "Terça-feira", "Quarta-feira", "Quinta-feira", "Sexta-feira", "Sábado")
    dist_rows = []
    for d_idx in range(1, 8):
        s_a, s_n = ind_ant[d_idx]["SERVICOS"], ind_nov[d_idx]["SERVICOS"]
        u_a, u_n = ind_ant[d_idx]["SUPRA"], ind_nov[d_idx]["SUPRA"]
        desc_n, dif_s = ind_nov[d_idx]["DESCANSO"], s_n - s_a
        cor_l = (198, 239, 206) if dif_s > 0 else ((255, 199, 206) if dif_s < 0 else (248, 248, 248))
        dist_rows.append((nomes_dias[d_idx-1], f"{s_a} -> {s_n}", f"{dif_s:+d}", f"{u_a} -> {u_n}", str(desc_n), str(s_n+u_n+desc_n), cor_l))

    base_dt = datetime.strptime(data_ini_str, "%Y-%m-%d").date()
    if base_dt.weekday() != 6:
        base_dt = base_dt - timedelta(days=(base_dt.weekday() + 1) % 7)

    sem_rows = []
    for s_idx in range(max_os):
        dt_sem = base_dt + timedelta(days=s_idx * 7)
        os_ini = (s_idx * 7) % max_os + 1
        os_fim = (s_idx * 7 + 6) % max_os + 1
        ha, hn = sems_ant[s_idx], sems_nov[s_idx]
        sem_rows.append((
            f"Sem {s_idx + 1:03d}",
            dt_sem.strftime("%d/%m/%Y"),
            f"OS {os_ini} a {os_fim}",
            fmt_hm(ha),
            fmt_hm(hn),
            fmt_hm(hn - ha, True),
            False
        ))
        if (s_idx + 1) % 12 == 0:
            bloco_n = (s_idx + 1) // 12
            ini_s = s_idx - 11
            sa12 = sum(sems_ant[ini_s:s_idx + 1])
            sn12 = sum(sems_nov[ini_s:s_idx + 1])
            sem_rows.append((
                f"BLOCO {bloco_n}",
                f"Sem {ini_s + 1} a {s_idx + 1}",
                "CÔMPUTO 12 SEMANAS",
                fmt_hm(sa12),
                fmt_hm(sn12),
                fmt_hm(sn12 - sa12, True),
                True
            ))

    pdf_completo = gerar_pdf_nativo(lista_os_alt, lista_cb_mov, lista_rep_alt, balanco_rows, dist_rows, sem_rows, titulo_esc=titulo_esc, so_os=False)
    pdf_so_os = gerar_pdf_nativo(lista_os_alt, lista_cb_mov, lista_rep_alt, balanco_rows, dist_rows, sem_rows, titulo_esc=titulo_esc, so_os=True)
    resumo = {"rep_ant": rep_tot_ant, "rep_nov": rep_tot_nov, "dif_rep": dif_rep, "scb": scb, "sos": sos, "h_ant": fmt_hm(m_ant), "h_nov": fmt_hm(m_nov)}
    return pdf_completo, pdf_so_os, resumo

aplicar_visual_cp("alfa-pendular-wext3_856.jpg")
if not verificar_acesso():
    st.stop()

if "base_comboios" not in st.session_state:
    st.session_state["base_comboios"] = carregar_base_comboios()

aba_comp, aba_edit, aba_conv = st.tabs(["📊 Comparar Escalas", "✏ Editor & Simulador de OS", "🔄 Converter PDF → Excel"])

with aba_comp:
    arq_ant = st.file_uploader("1. Escala Anterior (Excel ou PDF)", type=["xlsx", "pdf"], key="ant")
    arq_nov = st.file_uploader("2. Escala Nova (Excel ou PDF)", type=["xlsx", "pdf"], key="nov")
    data_ini = st.date_input("Início da Escala (Dom)", value=datetime(2026, 11, 22))
    if arq_nov:
        d_preview, meta_nov = ler_ficheiro_carregado(arq_nov)
        arq_nov.seek(0)
        with st.expander(f"👁 Visualizar Escala: {meta_nov['Deposito']} ({meta_nov['Escala']} — {obter_total_os(d_preview)} OS)", expanded=True):
            filtro_os = st.text_input("Filtrar por OS ou Comboio:", placeholder="Ex: 117 ou 4670")
            df_prev = pd.DataFrame(d_preview)[["OS", "Dias", "LocalApr", "HoraApr", "Serv", "LocalRet", "HoraRet", "PNT", "RepFora"]]
            if filtro_os.strip():
                df_prev = df_prev[df_prev["OS"].astype(str).str.contains(filtro_os.strip()) | df_prev["Serv"].str.contains(filtro_os.strip(), case=False)]
            st.dataframe(df_prev, use_container_width=True, hide_index=True)

    if arq_ant and arq_nov:
        if st.button("🔍 Comparar Escalas", type="primary", use_container_width=True):
            with st.spinner("A processar escalas..."):
                arq_ant.seek(0)
                arq_nov.seek(0)
                d_a, _ = ler_ficheiro_carregado(arq_ant)
                d_n, meta_n = ler_ficheiro_carregado(arq_nov)
                p_comp, p_os, res = processar_comparacao_mobile(d_a, d_n, data_ini.strftime("%Y-%m-%d"), titulo_esc=meta_n["Escala"])
                st.session_state["mob_res"] = (p_comp, p_os, res, meta_n["Escala"])

    if "mob_res" in st.session_state:
        p_comp, p_os, res, cod_esc_res = st.session_state["mob_res"]
        st.success(f"Comparação concluída ({cod_esc_res})!")
        c1, c2 = st.columns(2)
        c1.metric("Repousos Fora", f"{res['rep_ant']} → {res['rep_nov']}", f"{res['dif_rep']:+d}")
        c2.metric("Saldo Comboios", f"{res['scb']:+d}")
        c3, c4 = st.columns(2)
        c3.metric("Saldo OS Serviço", f"{res['sos']:+d}")
        c4.metric("Média Horas/Sem", res["h_nov"], f"Antes: {res['h_ant']}")
        st.download_button("📕 Descarregar PDF Completo", data=bytes(p_comp or b""), file_name=f"Comparacao_{cod_esc_res}.pdf", mime="application/pdf")
        st.download_button("📋 Descarregar PDF Só OS Alteradas", data=bytes(p_os or b""), file_name=f"OS_Alteradas_{cod_esc_res}.pdf", mime="application/pdf")


with aba_edit:
    st.markdown("Edita as **OS pretendidas** e marca **Simular** nas linhas a auditar.")
    arq_sim = st.file_uploader("Carrega a Escala Base (.xlsx ou .pdf)", type=["xlsx", "pdf"], key="sim")
    if arq_sim:
        d_sim, meta_sim = ler_ficheiro_carregado(arq_sim)
        arq_sim.seek(0)
        tot_os_sim = obter_total_os(d_sim)
        sede_sim = meta_sim.get("Sede", "COB")
        os_sel = st.multiselect("Seleciona as OS:", options=list(range(1, tot_os_sim + 1)), default=[min(117, tot_os_sim)])
        if os_sel:
            linhas_orig = [x for x in d_sim if x["OS"] in os_sel]
            df_edit_base = pd.DataFrame(linhas_orig)[["OS", "Dias", "LocalApr", "HoraApr", "Serv", "LocalRet", "HoraRet", "PNT", "RepFora"]].copy()
            df_edit_base.insert(0, "Simular", True)
            df_editado = st.data_editor(df_edit_base, use_container_width=True, hide_index=True, num_rows="dynamic", key="editor_os_sim")
            if st.button("🧪 Simular e Auditar Linhas Selecionadas", type="primary", use_container_width=True):
                df_sel = df_editado[df_editado["Simular"] == True].copy()
                infracoes, linhas_comp, para_auditar = [], [], []
                for _, row in df_sel.iterrows():
                    os_num, serv_txt, dias_txt = int(row["OS"]), str(row["Serv"]).strip(), str(row["Dias"]).strip()
                    loc_a, hora_a, loc_r, hora_r, pnt_c, als = auditar_linha_editada(serv_txt, st.session_state["base_comboios"], sede=sede_sim)
                    loc_a = str(row["LocalApr"]).strip() or loc_a
                    hora_a = str(row["HoraApr"]).strip() or hora_a
                    loc_r = str(row["LocalRet"]).strip() or loc_r
                    hora_r = str(row["HoraRet"]).strip() or hora_r
                    pnt_c = str(row["PNT"]).strip() or pnt_c
                    for al in [a for a in als if "PNT" not in a]:
                        infracoes.append(f"OS {os_num:03d} [{dias_txt}]: {al}")
                    para_auditar.append({"OS": os_num, "Dias": dias_txt, "Dias_Efet": dias_txt, "LocalApr": loc_a, "HoraApr": hora_a, "Serv": serv_txt, "LocalRet": loc_r, "HoraRet": hora_r, "PNT": pnt_c, "RepFora": bool(row["RepFora"])})
                    linhas_comp.append((f"OS {os_num:03d} ({dias_txt})", "Original", f"[{dias_txt}] {hora_a}-{hora_r} | {serv_txt} ({pnt_c})"))
                infracoes.extend(auditar_rotacao_bidirecional(para_auditar, d_sim, sede=sede_sim))
                for item in (infracoes or ["✅ Sem infrações detetadas!"]):
                    st.error(item) if item.startswith("🔴") else st.success(item)
                pdf_sim = gerar_pdf_impacto_simulacao(linhas_comp, infracoes or ["Sem infrações."], titulo_esc=meta_sim.get("Escala", "COBR20"))
                st.download_button("📄 Descarregar PDF Simulação", data=pdf_sim, file_name="Simulacao.pdf", mime="application/pdf", use_container_width=True)

with aba_conv:
    pdf_conv = st.file_uploader("Carrega o PDF da Escala CP", type=["pdf"], key="conv")
    if pdf_conv and st.button("⚙ Converter PDF → Excel (.xlsx)", type="primary", use_container_width=True):
        xlsx_bytes, lidas, tot_esp, em_falta = converter_pdf_para_excel_validado(pdf_conv)
        st.download_button("📗 Descarregar Excel Oficial (.xlsx)", data=xlsx_bytes, file_name=pdf_conv.name.replace(".pdf", ".xlsx"), mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
