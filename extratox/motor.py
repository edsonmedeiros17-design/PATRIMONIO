import pdfplumber, pandas as pd, re, io
from datetime import datetime
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

RUBRICAS_MESTRE = {
    "CESTA": r"\bCESTA\b",
    "PACOTE": r"\bPACOTE\b",
    "MORA DE OPERAÇÃO": r"MORA\s+DE\s+OPERA[CÇ]AO|MORA\s+OPERA[CÇ]AO\b",
    "MORA CREDITO PESSOAL": r"MORA\s+CREDITO\s+PESSOAL|MORA\s+CRED\s+PESS|MORA\s+CP\b",
    "MORA OPERACAO DE CREDITO": r"MORA\s+OPERA[CÇ]AO\s+DE\s+CREDITO|MORA\s+OPER\s+CRED",
    "BX": r"\bBX\b",
    "PARCELA CREDITO PESSOAL": r"PARCELA\s+CREDITO\s+PESSOAL|PARC\s+CRED\s+PESS|PARCELA\s+CP\b",
    "GASTOS CARTAO DE CREDITO": r"GASTOS\s+CART[AÃ]O|FATURA\s+CART[AÃ]O|CART[AÃ]O\s+DE\s+CREDITO(?!\s+ANUIDADE)",
    "SEGURO": r"\bSEGURO\b|\bSEGURADORA\b|\bSEG\s",
    "ADIANT": r"\bADIANT|\bADIANTAMENTO\b",
    "APLIC": r"\bAPLICA[CÇ]AO\b|\bAPLIC\b",
    "ENCARGOS": r"\bENCARGOS?\b|\bENC\s+LIMITE\b|\bLIMITE\s+DE\s+CRED\b",
    "ANUIDADE": r"\bANUIDADE\b|CART[AÃ]O\s+CREDITO\s+ANUIDADE",
    "OPERACOES VENCIDAS": r"OPERA[CÇ][OÕ]ES\s+VENCIDAS",
    "BRADESCO VIDA E PREVIDENCIA": r"BRADESCO\s+VIDA|VIDA\s+E\s+PREVID[EÊ]NCIA|APORTE\s+VGBL|PAGTO.*VIDA",
    "TITULO DE CAPITALIZACAO": r"T[IÍ]TULO\s+DE\s+CAPITALIZ|\bCAPITALIZ[AÇ]",
    "AUTO RE": r"\bAUTO\s+RE\b|\bAUTORE\b",
    "SAQUE TERMINAL": r"\bSAQUECORRESPONDENTE\b|\bSAQUETERMINAL\b|\bSAQUE\s+CORRESPONDENTE\b|\bSAQUE\s+TERMINAL\b|\bSAQUEPREMIUM\b",
    "EXTRATO MES": r"TARIFA\s+EMISSAO\s+EXTRATO",
}

TERMOS_EXCLUSAO = r"TRANSF|SALDO|SDO|TRANSFERENCIA|SALARIO"
CABECALHOS_PREFIXOS = ['BRADESCO CELULAR','DATA:','NOME:','EXTRATO DE:','DATA HISTÓRICO','DATA HISTORICO','FOLHA:','TOTAL']

def _extrair_debito(texto_up):
    vals = re.findall(r'\d{1,3}(?:\.\d{3})*,\d{2}(?!\s*%)', texto_up)
    if not vals: return None
    return vals[-2] if len(vals) >= 2 else vals[0]

def _detectar_rubrica(texto_up, rubricas_alvo):
    if "%" in texto_up: return None
    for nome in rubricas_alvo:
        if re.search(RUBRICAS_MESTRE[nome], texto_up): return nome
    return None

def _eh_cabecalho(texto_up):
    return any(texto_up.startswith(p.upper()) for p in CABECALHOS_PREFIXOS)

def _agrupar_linhas_por_y(words, tolerancia_y=5):
    if not words: return []
    linhas = [[words[0]]]
    for w in words[1:]:
        if abs(w['top'] - linhas[-1][0]['top']) <= tolerancia_y:
            linhas[-1].append(w)
        else:
            linhas.append([w])
    return linhas

def realizar_auditoria(arquivo, rubricas_alvo):
    resultados = []
    with pdfplumber.open(arquivo) as pdf:
        data_atual = None
        apos_excl  = False
        pendentes  = []
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            if not words: continue
            grupos = _agrupar_linhas_por_y(words, tolerancia_y=5)
            linhas = []
            for grupo in grupos:
                grupo_s  = sorted(grupo, key=lambda w: w['x0'])
                texto_up = ' '.join(w['text'] for w in grupo_s).upper().strip()
                data_col = None
                for w in grupo_s:
                    if w['x0'] < 80:
                        m = re.search(r'(\d{2}/\d{2}/\d{2,4})', w['text'])
                        if m: data_col = m.group(1); break
                X_DEBITO_MIN, X_DEBITO_MAX = 445, 520
                valor_debito = None
                for w in grupo_s:
                    if X_DEBITO_MIN <= w['x0'] <= X_DEBITO_MAX:
                        m = re.search(r'(\d{1,3}(?:\.\d{3})*,\d{2})(?!\s*%)', w['text'])
                        if m: valor_debito = m.group(1); break
                linhas.append({'texto': texto_up, 'data_col': data_col, 'valor': valor_debito})
            for idx, linha in enumerate(linhas):
                txt     = linha['texto']
                eh_excl = bool(re.search(TERMOS_EXCLUSAO, txt))
                if linha['data_col']:
                    if eh_excl:
                        if pendentes:
                            for p in pendentes: p['DATA'] = linha['data_col']; resultados.append(p)
                            pendentes = []
                        apos_excl = True
                    else:
                        data_atual = linha['data_col']
                        apos_excl  = False
                        if pendentes:
                            for p in pendentes: p['DATA'] = data_atual; resultados.append(p)
                            pendentes = []
                if not txt or _eh_cabecalho(txt): continue
                if "%" in txt and not linha['data_col']: continue
                if eh_excl: continue
                rubrica = _detectar_rubrica(txt, rubricas_alvo)
                if not rubrica: continue
                valor_final = linha['valor']
                if not valor_final and idx > 0:
                    ant = linhas[idx-1]
                    if ant['valor'] and not _detectar_rubrica(ant['texto'], rubricas_alvo) and not bool(re.search(TERMOS_EXCLUSAO, ant['texto'])):
                        valor_final = ant['valor']
                if not valor_final:
                    for k in range(idx+1, min(len(linhas), idx+4)):
                        prox = linhas[k]
                        if re.search(TERMOS_EXCLUSAO, prox['texto']): break
                        if _detectar_rubrica(prox['texto'], rubricas_alvo): break
                        if "%" in prox['texto'] and not prox['data_col']: continue
                        if prox['valor']:
                            if prox['data_col']: break
                            valor_final = prox['valor']; break
                if not valor_final: continue
                RUBRICAS_DATA_INFERIOR = {"EXTRATO MES", "SAQUE TERMINAL"}
                usa_data_inferior = apos_excl or (rubrica in RUBRICAS_DATA_INFERIOR and not linha["data_col"])
                if usa_data_inferior:
                    pendentes.append({"DATA": None, "CATEGORIA": rubrica, "VALOR": valor_final, "HISTÓRICO": txt[:80]})
                elif data_atual:
                    resultados.append({"DATA": data_atual, "CATEGORIA": rubrica, "VALOR": valor_final, "HISTÓRICO": txt[:80]})
    if pendentes:
        for p in pendentes:
            if p['DATA'] is None: p['DATA'] = '00/00/0000'
            resultados.append(p)
    vistos2 = set()
    resultado_final = []
    for r in resultados:
        hist = r.get('HISTÓRICO','')
        tem_valores = bool(re.search(r'\d{1,3}(?:\.\d{3})*,\d{2}', hist))
        chave = (r['DATA'], r['CATEGORIA'], r['VALOR'], hist[:80])
        if tem_valores:
            if chave not in vistos2: vistos2.add(chave); resultado_final.append(r)
        else:
            resultado_final.append(r)
    return resultado_final

def fix_date(d):
    p = d.split('/')
    if len(p)==3 and len(p[2])==2: p[2]="20"+p[2]
    return "/".join(p)

def gerar_excel_calculos(df, rubrica_nome):
    df = df.copy()
    df['DT']      = pd.to_datetime(df['DATA'].apply(fix_date), format='%d/%m/%Y', errors='coerce')
    df['ANO']     = df['DT'].dt.year
    df['MES_NUM'] = df['DT'].dt.month
    df['V_NUM']   = df['VALOR'].str.replace('.','',regex=False).str.replace(',','.',regex=False).astype(float)
    agrupado = df.groupby(['ANO','MES_NUM'])['V_NUM'].sum().reset_index()
    wb = Workbook(); ws = wb.active; ws.title = "Tabela de Cálculos"
    font_titulo = Font(bold=True,size=11,color="FFFFFF")
    font_header = Font(bold=True,size=10)
    font_valor  = Font(bold=False,size=10)
    font_total  = Font(bold=True,size=10)
    fill_cinza  = PatternFill(start_color="9C9C9C",end_color="9C9C9C",fill_type="solid")
    fill_branco = PatternFill(start_color="F6F6F6",end_color="F6F6F6",fill_type="solid")
    fill_vazio  = PatternFill(start_color="FFFFFF",end_color="FFFFFF",fill_type="solid")
    borda       = Border(left=Side(style='thin',color="AAAAAA"),right=Side(style='thin',color="AAAAAA"),top=Side(style='thin',color="AAAAAA"),bottom=Side(style='thin',color="AAAAAA"))
    borda_t     = Border(left=Side(style='medium',color="707070"),right=Side(style='medium',color="707070"),top=Side(style='medium',color="707070"),bottom=Side(style='medium',color="707070"))
    al_c = Alignment(horizontal='center',vertical='center',wrap_text=True)
    al_r = Alignment(horizontal='right',vertical='center')
    anos = sorted(agrupado['ANO'].dropna().astype(int).unique()) or [datetime.now().year]
    last_col = len(anos)+1; last_let = get_column_letter(last_col)
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=last_col)
    c=ws.cell(row=1,column=1,value=f'VALORES DESCONTADOS INDEVIDAMENTE\n"{rubrica_nome}"')
    c.font=font_titulo;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t;ws.row_dimensions[1].height=42
    ws.row_dimensions[2].height=22
    c=ws.cell(row=2,column=1,value="MESES");c.font=font_header;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t
    for idx,ano in enumerate(anos):
        c=ws.cell(row=2,column=idx+2,value=int(ano));c.font=font_header;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t
    meses=["JANEIRO","FEVEREIRO","MARÇO","ABRIL","MAIO","JUNHO","JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO"]
    for m_idx,mes in enumerate(meses):
        row=m_idx+3;ws.row_dimensions[row].height=18
        c=ws.cell(row=row,column=1,value=mes);c.font=font_header;c.fill=fill_cinza;c.alignment=al_c;c.border=borda
        for a_idx,ano in enumerate(anos):
            col=a_idx+2
            val=agrupado[(agrupado['ANO']==ano)&(agrupado['MES_NUM']==m_idx+1)]['V_NUM'].sum()
            c=ws.cell(row=row,column=col,value=val if val>0 else None)
            c.fill=fill_branco if val>0 else fill_vazio;c.border=borda;c.alignment=al_r;c.font=font_valor
            if val>0: c.number_format='"R$" #,##0.00'
    row_anual=15;ws.row_dimensions[row_anual].height=20
    c=ws.cell(row=row_anual,column=1,value="VALOR ANUAL:");c.font=font_total;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t
    for idx,ano in enumerate(anos):
        col=idx+2;col_let=get_column_letter(col)
        c=ws.cell(row=row_anual,column=col,value=f"=SUM({col_let}3:{col_let}14)")
        c.font=font_total;c.fill=fill_branco;c.border=borda_t;c.alignment=al_r;c.number_format='"R$" #,##0.00'
    row_total=16;ws.row_dimensions[row_total].height=20
    c=ws.cell(row=row_total,column=1,value="VALOR TOTAL:");c.font=font_total;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t
    ws.merge_cells(start_row=row_total,start_column=2,end_row=row_total,end_column=last_col)
    c=ws.cell(row=row_total,column=2,value=f"=SUM(B{row_anual}:{last_let}{row_anual})")
    c.font=font_total;c.fill=fill_branco;c.border=borda_t;c.alignment=al_r;c.number_format='"R$" #,##0.00'
    row_dobro=17;ws.row_dimensions[row_dobro].height=20;ws.row_dimensions[row_dobro+1].height=20
    ws.merge_cells(start_row=row_dobro,start_column=1,end_row=row_dobro+1,end_column=1)
    c=ws.cell(row=row_dobro,column=1,value="VALOR EM DOBRO\nART. 42 DO CDC")
    c.font=font_total;c.fill=fill_cinza;c.alignment=al_c;c.border=borda_t
    ws.merge_cells(start_row=row_dobro,start_column=2,end_row=row_dobro+1,end_column=last_col)
    c=ws.cell(row=row_dobro,column=2,value=f"=B{row_total}*2")
    c.font=font_total;c.fill=fill_branco;c.border=borda_t;c.alignment=al_r;c.number_format='"R$" #,##0.00'
    ws.column_dimensions['A'].width=22
    for i in range(2,last_col+1): ws.column_dimensions[get_column_letter(i)].width=16
    ws.freeze_panes='B3'
    output=io.BytesIO();wb.save(output);return output.getvalue()
