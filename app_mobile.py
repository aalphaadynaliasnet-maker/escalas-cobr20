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
                col_lapr, col_lret = locais_idx, locais_idx
            elif len(locais_idx) == 1 and locais_idx > col_serv:
                col_lret = locais_idx
            if len(horas_idx) >= 2:
                col_hapr, col_hret = horas_idx, horas_idx
            elif len(horas_idx) == 1 and horas_idx > col_serv:
                col_hret = horas_idx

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
                elif lret_up and na_sede:
                    reps, repf = "X", ""
                elif tem_x_fora and not tem_x_sede:
                    reps, repf = "", "X"
                else:
                    reps, repf = "X", ""

            if c_dias or serv or pnt:
                dados.append({
                    "OS": os_atual, "Dias": c_dias, "Dias_Efet": dias_atual,
                    "LocalApr": lapr, "HoraApr": hapr, "Serv": serv,
                    "LocalRet": lret, "HoraRet": hret, "PNT": pnt,
                    "RepSede": reps.upper() == "X", "RepFora": repf.upper() == "X", "Obs": obs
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
        todas_linhas = []
        with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
            txt1 = pdf.pages.extract_text() or ""
            m_esc = re.search(r'\b([A-Z]{3}R\d{2})\b', txt1)
            if m_esc:
                meta["Escala"] = m_esc.group(1)
                meta["Sede"] = m_esc.group(1)[:3]
                meta["Deposito"] = identificar_deposito(txt1, meta["Sede"])
            for pagina in pdf.pages:
                for tabela in pagina.extract_tables():
                    todas_linhas.extend(tabela)
        return processar_linhas_brutas(todas_linhas, sede=meta["Sede"]), meta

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
    total_rep = 0
    for os_n in range(1, max_os + 1):
        dias_rep = set()
        for x in dados:
            if x["OS"] == os_n and x["RepFora"]:
                pares = expandir(x["Dias_Efet"])
                if pares:
                    dias_rep.update(d for d, _ in pares)
                elif x["Dias_Efet"]:
                    dias_rep.add(x["Dias_Efet"])
        total_rep += len(dias_rep)
    return total_rep

def calcular_semanas_detalhado(dados, data_ini_str, max_os):
    regras_os = {os_n: [] for os_n in range(1, max_os + 1)}
    for os_n in range(1, max_os + 1):
        por_regra = {}
        for x in [k for k in dados if k.get("OS") == os_n]:
            reg = str(x.get("Dias_Efet", "")).strip()
            if not reg:
                continue
            m_pnt = re.match(r'^(\d{1,2}):(\d{2})', str(x.get("PNT", "")).strip())
            mins_linha = int(m_pnt.group(1)) * 60 + int(m_pnt.group(2)) if m_pnt else 0
            if reg not in por_regra or mins_linha > por_regra[reg]:
                por_regra[reg] = mins_linha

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
    l_os = (20, 46, 105, 105)
    cabecalho_tabela(["OS", "Tipo de Alteração", "Escala Anterior", "Escala Nova (Negrito)"], l_os)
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
        pdf.cell(0, 6, limpar_latin1(f"- {inf}"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(31, 78, 120)
    pdf.cell(0, 7, limpar_latin1("2. Comparação das OS Editadas (Original vs. Simulação)"), new_x="LMARGIN", new_y="NEXT")
    l_sim = (20, 128, 128)
    pdf.set_fill_color(31, 78, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.5)
    for c, w in zip(["OS", "Original", "Editada (Simulação)"], l_sim):
        pdf.cell(w, 7, limpar_latin1(c), border=1, align="C", fill=True)
    pdf.ln()
    pdf.set_text_color(20, 20, 20)
    for os_s, orig_t, edit_t in linhas_comp:
        pdf.set_fill_color(198, 239, 206)
        pdf.set_font("Helvetica", "B", 8)
        pdf.cell(l_sim, 10, limpar_latin1(os_s), border=1, align="C", fill=True)
        pdf.set_font("Helvetica", "", 7.5)
        pdf.cell(l_sim, 10, limpar_latin1(orig_t[:85]), border=1, fill=True)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.cell(l_sim, 10, limpar_latin1(edit_t[:85]), border=1, fill=True)
        pdf.ln()
    return bytes(pdf.output())


def converter_pdf_para_excel_validado(uploaded_pdf):
    bytes_data = uploaded_pdf.read()
    todas_linhas = []
    data_vigor, num_alt, cod_esc = "22/11/2026", "ALTERAÇÃO", "ORV_CP"
    lista_sf_pdf = []
    with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
        txt_p1 = pdf.pages.extract_text() or ""
        m_dt = re.search(r'\b(\d{2}/\d{2}/\d{4})\b', txt_p1)
        if m_dt: data_vigor = m_dt.group(1)
        m_al = re.search(r'(\d+ª\s+ALTERAÇÃO)', txt_p1)
        if m_al: num_alt = m_al.group(1)
        m_es = re.search(r'\b([A-Z]{3}R\d{2})\b', txt_p1)
        if m_es: cod_esc = m_es.group(1)
        for pag in pdf.pages:
            palavras = pag.extract_words() or []
            x_s, x_f = None, None
            for w in palavras:
                t = w["text"].strip()
                if t == "S" and w["top"] < 180 and w["x0"] > 450:
                    x_s = (w["x0"] + w["x1"]) / 2.0
                elif t == "F" and w["top"] < 180 and w["x0"] > 450:
                    x_f = (w["x0"] + w["x1"]) / 2.0
            if x_s is not None and x_f is not None:
                meio_sf = (x_s + x_f) / 2.0
                cruzes_pag = [w for w in palavras if w["text"].strip().upper() == "X" and (x_s - 20) <= w["x0"] <= (x_f + 20) and w["top"] > 120]
                cruzes_pag.sort(key=lambda item: item["top"])
                for w in cruzes_pag:
                    cx = (w["x0"] + w["x1"]) / 2.0
                    lista_sf_pdf.append("S" if cx <= meio_sf else "F")
            for tabela in pag.extract_tables():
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

    ws.append(["EM VIGOR DESDE", "CATEGORIA", "", f"{num_alt} EM VIGOR A PARTIR DE:", "", "ESCALA", "DEPÓSITO DE REVISÃO", "", "", "", ""])
    ws.append(["31/05/2020", "Operador de Revisão e Venda", "", data_vigor, "", cod_esc, "NACIONAL CP", "", "", "", ""])
    ws.append([""] * 11)
    ws.append(["OS", "Dias da Semana", "Apresentação", "", "Designação dos Serviços", "Ret. Prevista", "", "PNT", "REP", "", "Obs"])
    ws.append(["", "", "Local", "Hora", "", "Local", "Hora", "", "S", "F", ""])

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
    idx_cruz = 0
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
        tem_rep = item["RepSede"] or item["RepFora"]
        if tem_rep and idx_cruz < len(lista_sf_pdf):
            tipo_sf = lista_sf_pdf[idx_cruz]
            idx_cruz += 1
            rep_s_val = "X" if tipo_sf == "S" else ""
            rep_f_val = "X" if tipo_sf == "F" else ""
        else:
            rep_s_val = "X" if item["RepSede"] else ""
            rep_f_val = "X" if item["RepFora"] else ""
        ws.append([col_os_val, item["Dias"], item["LocalApr"], item["HoraApr"], item["Serv"], item["LocalRet"], item["HoraRet"], item["PNT"], rep_s_val, rep_f_val, item["Obs"]])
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
