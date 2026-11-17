"""
conciliador/regras_contas.py — Conciliador de Contas 989/1677 (sem interface).

    load_and_prepare   — lê o razão (colunas DEBITO/CREDITO, coluna TIPO ou abas DEBITO/CREDITO)
    auto_conciliar     — 1×1, 1×N e M×N dentro de ± MARGEM_ERRO e da janela de dias
    exportar_xlsx      — CONCILIADOS, DEBITOS_PENDENTES, CREDITOS_PENDENTES e RESUMO
    perfis             — progresso salvo por empresa e conta em ~/.conciliador_989/perfis (pickle)
    Sessao / Confronto — o estado de uma conta (ou do confronto 989 × 1677) e as ações sobre ele:
                         conciliar tudo, conciliar seleção, desfazer, salvar e carregar perfil

Usado pela tela nova (ui_qt/conciliador.py). A tela antiga (conciliador/contas.py) usa o motor,
os perfis e o Excel daqui; as ações da Sessao repetem as dela, com as mesmas regras.
"""
import json
import os
import pickle
import re
from datetime import datetime

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ══════════════════════════════════════════════════════════════
# PERSISTÊNCIA DE PERFIS (SALVAR/CARREGAR PROGRESSO POR EMPRESA)
# ══════════════════════════════════════════════════════════════

PERFIS_DIR = os.path.join(os.path.expanduser("~"), ".conciliador_989", "perfis")
os.makedirs(PERFIS_DIR, exist_ok=True)
INDEX_PATH = os.path.join(PERFIS_DIR, "_index.json")

CONTAS = ["989", "1677"]   # contas suportadas pelo seletor (expansível)


def slug_perfil(nome: str) -> str:
    """Converte o nome da empresa em um identificador de arquivo seguro."""
    s = re.sub(r'[^\w\-]+', '_', (nome or '').strip(), flags=re.UNICODE)
    s = s.strip('_').upper()
    return s or "PERFIL"


def caminho_perfil(slug: str, conta: str) -> str:
    """Perfis são armazenados em subpastas por conta, evitando colisão
    entre uma mesma empresa com progresso separado em contas diferentes."""
    pasta = os.path.join(PERFIS_DIR, conta)
    os.makedirs(pasta, exist_ok=True)
    return os.path.join(pasta, f"{slug}.pkl")


def carregar_index() -> list:
    if not os.path.exists(INDEX_PATH):
        return []
    try:
        with open(INDEX_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return []


def salvar_index(lista: list) -> None:
    with open(INDEX_PATH, 'w', encoding='utf-8') as f:
        json.dump(lista, f, ensure_ascii=False, indent=2)


def upsert_index(entry: dict) -> None:
    """Chave composta (slug, conta) — a mesma empresa pode ter um perfil
    distinto em cada conta."""
    lista = [e for e in carregar_index()
             if not (e['slug'] == entry['slug'] and e.get('conta') == entry.get('conta'))]
    lista.append(entry)
    salvar_index(lista)


def remover_index(slug: str, conta: str) -> None:
    salvar_index([e for e in carregar_index()
                  if not (e['slug'] == slug and e.get('conta') == conta)])


# ══════════════════════════════════════════════════════════════
# MOTOR DE CONCILIAÇÃO
# ══════════════════════════════════════════════════════════════

def extract_lj(historico: str):
    m = re.search(r'LJ\s*0*(\d+)', str(historico), re.IGNORECASE)
    return m.group(1).lstrip('0') if m else None


def extract_lj_partida(conta_partida):
    """Extrai o número da loja do débito a partir de CONTA_PARTIDA (formato 'XX - YYY')."""
    m = re.match(r'^\s*(\d+)\s*[-–]', str(conta_partida))
    return m.group(1).lstrip('0') if m else None


def _normalizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza nomes de colunas: strip, upper, espaços → underscore."""
    df.columns = [c.strip().upper().replace(' ', '_') for c in df.columns]
    return df


def load_and_prepare(path: str):
    """Lê planilha no novo formato (colunas DEBITO e CREDITO separadas)
    ou nos formatos legados (coluna TIPO ou duas abas)."""
    xl  = pd.ExcelFile(path)

    # ── Detecta formato ────────────────────────────────────────────────────
    if 'DEBITO' in xl.sheet_names and 'CREDITO' in xl.sheet_names:
        # Legado: duas abas separadas
        deb  = _normalizar_colunas(pd.read_excel(xl, sheet_name='DEBITO',  header=0))
        cred = _normalizar_colunas(pd.read_excel(xl, sheet_name='CREDITO', header=0))
        # Garante coluna de valor unificada
        for df in (deb, cred):
            if 'VALOR' in df.columns and 'VALOR_ORIG' not in df.columns:
                df.rename(columns={'VALOR': 'VALOR_ORIG'}, inplace=True)
    else:
        # Aba única — novo padrão ou legado com coluna TIPO
        raw = _normalizar_colunas(pd.read_excel(xl, header=0))

        if 'DEBITO' in raw.columns and 'CREDITO' in raw.columns:
            # ── Novo padrão: colunas DEBITO e CREDITO separadas ────────────
            # Linhas com valor em DEBITO → DataFrame de débitos
            deb_mask  = raw['DEBITO'].notna()  & (raw['DEBITO']  != 0)
            cred_mask = raw['CREDITO'].notna() & (raw['CREDITO'] != 0)

            deb  = raw[deb_mask].copy().reset_index(drop=True)
            cred = raw[cred_mask].copy().reset_index(drop=True)

            deb['VALOR_ORIG']  = deb['DEBITO'].abs().round(2)
            cred['VALOR_ORIG'] = cred['CREDITO'].abs().round(2)

        elif 'TIPO' in raw.columns:
            # Legado: aba única com coluna TIPO
            if 'VALOR' in raw.columns and 'VALOR_ORIG' not in raw.columns:
                raw.rename(columns={'VALOR': 'VALOR_ORIG'}, inplace=True)
            deb  = raw[raw['TIPO'].str.upper() == 'DEBITO'].copy().reset_index(drop=True)
            cred = raw[raw['TIPO'].str.upper() == 'CREDITO'].copy().reset_index(drop=True)
        else:
            raise ValueError(
                "Formato de planilha não reconhecido. "
                "Esperado: colunas DEBITO/CREDITO, coluna TIPO, ou abas DEBITO/CREDITO.")

    # ── Limpeza comum ──────────────────────────────────────────────────────
    for df in (deb, cred):
        df.dropna(subset=['VALOR_ORIG', 'DATA'], inplace=True)
        df['DATA'] = pd.to_datetime(df['DATA'], dayfirst=True, errors='coerce')
        df.dropna(subset=['DATA'], inplace=True)
        df['VALOR_ORIG'] = df['VALOR_ORIG'].abs().round(2)
        df.reset_index(drop=True, inplace=True)

    deb['_ID']      = ['D' + str(i) for i in deb.index]
    cred['_ID']     = ['C' + str(i) for i in cred.index]

    # Loja no crédito: extraída do HISTORICO (LJ XX)
    cred['LJ_NUM']  = cred['HISTORICO'].apply(extract_lj)

    # Loja no débito: FILIAL (novo modelo) ou CONTA_PARTIDA (legado)
    if 'FILIAL' in deb.columns:
        deb['LJ_DEB'] = deb['FILIAL'].apply(
            lambda v: str(int(v)).lstrip('0') if pd.notna(v) else None)
    elif 'CONTA_PARTIDA' in deb.columns:
        deb['LJ_DEB'] = deb['CONTA_PARTIDA'].apply(extract_lj_partida)
    else:
        deb['LJ_DEB'] = None

    deb['_STATUS']  = 'PENDENTE'
    cred['_STATUS'] = 'PENDENTE'
    deb['_GRUPO']   = None
    cred['_GRUPO']  = None
    return deb, cred


def _lojas_compativeis(lj_deb, lj_cred):
    """True se ambas as lojas forem None/desconhecidas OU iguais."""
    if lj_deb is None or lj_cred is None:
        return True   # sem informação → não restringe
    return str(lj_deb).strip() == str(lj_cred).strip()


MARGEM_ERRO = 1.00   # tolerância de ± R$ 1,00 na conciliação automática e manual


def auto_conciliar(deb: pd.DataFrame, cred: pd.DataFrame, janela_dias: int = 2,
                   ignorar_loja: bool = False):
    grupos = []
    gid_counter = [0]

    def novo_grupo(ids_deb, ids_cred, metodo):
        gid_counter[0] += 1
        gid = f"G{gid_counter[0]:05d}"
        for iid in ids_deb:
            i = deb.index[deb['_ID'] == iid][0]
            deb.at[i, '_STATUS'] = 'CONCILIADO'
            deb.at[i, '_GRUPO']  = gid
        for iid in ids_cred:
            i = cred.index[cred['_ID'] == iid][0]
            cred.at[i, '_STATUS'] = 'CONCILIADO'
            cred.at[i, '_GRUPO']  = gid
        grupos.append({'gid': gid, 'deb': ids_deb, 'cred': ids_cred, 'metodo': metodo})

    # ── Rodada 1 — 1 Débito × 1 Crédito (mesma loja, mesma data ±janela) ──
    # Usa lista plana para suportar margem de ± MARGEM_ERRO
    cred_pend1 = [dict(row) for _, row in cred[cred['_STATUS'] == 'PENDENTE'].iterrows()]

    for _, drow in deb[deb['_STATUS'] == 'PENDENTE'].iterrows():
        val      = drow['VALOR_ORIG']
        data_deb = drow['DATA'].date()
        lj_deb   = drow.get('LJ_DEB')

        melhor, menor_delta, menor_diff = None, janela_dias + 1, MARGEM_ERRO + 1
        for crow in cred_pend1:
            if crow['_STATUS'] == 'CONCILIADO':
                continue
            diff = abs(crow['VALOR_ORIG'] - val)
            if diff > MARGEM_ERRO:
                continue
            if not ignorar_loja and not _lojas_compativeis(lj_deb, crow.get('LJ_NUM')):
                continue
            delta = abs((pd.Timestamp(crow['DATA']).date() - data_deb).days)
            if delta > janela_dias:
                continue
            # Prefere menor diferença de valor; empata por menor delta de data
            if diff < menor_diff or (diff == menor_diff and delta < menor_delta):
                melhor, menor_delta, menor_diff = crow, delta, diff

        if melhor:
            i = cred.index[cred['_ID'] == melhor['_ID']][0]
            cred.at[i, '_STATUS'] = 'CONCILIADO'
            for c in cred_pend1:
                if c['_ID'] == melhor['_ID']:
                    c['_STATUS'] = 'CONCILIADO'
            novo_grupo([drow['_ID']], [melhor['_ID']], 'AUTO_1x1')

    # ── Rodada 2 — 1 Débito × N Créditos (mesma loja) ──────────────────
    cred_pend2 = cred[cred['_STATUS'] == 'PENDENTE'].copy()
    for _, drow in deb[deb['_STATUS'] == 'PENDENTE'].sort_values(
            'VALOR_ORIG', ascending=False).iterrows():
        val_alvo = drow['VALOR_ORIG']
        data_deb = drow['DATA'].date()
        lj_deb   = drow.get('LJ_DEB')

        candidatos = cred_pend2[
            (cred_pend2['_STATUS'] == 'PENDENTE') &
            (cred_pend2['DATA'].apply(
                lambda d: abs((d.date() - data_deb).days)) <= janela_dias) &
            (cred_pend2['VALOR_ORIG'] <= val_alvo + MARGEM_ERRO) &
            (cred_pend2['LJ_NUM'].apply(lambda lj: True if ignorar_loja else _lojas_compativeis(lj_deb, lj)))
        ].sort_values('VALOR_ORIG', ascending=False)

        acumulado, sel = 0.0, []
        for _, crow in candidatos.iterrows():
            if round(acumulado + crow['VALOR_ORIG'], 2) <= val_alvo + MARGEM_ERRO:
                acumulado = round(acumulado + crow['VALOR_ORIG'], 2)
                sel.append(crow['_ID'])
                if abs(acumulado - val_alvo) <= MARGEM_ERRO:
                    break

        if abs(round(acumulado, 2) - val_alvo) <= MARGEM_ERRO and sel:
            for iid in sel:
                idx = cred_pend2.index[cred_pend2['_ID'] == iid][0]
                cred_pend2.at[idx, '_STATUS'] = 'CONCILIADO'
            novo_grupo([drow['_ID']], sel, 'AUTO_Nx1')

    # ── Rodada 3 — M Débitos × N Créditos (subconjuntos, mesma loja) ──────
    # Busca subconjuntos de débitos e créditos cujas somas se encaixam dentro
    # da margem de erro. Limita o tamanho dos subconjuntos para manter
    # performance (MAX_SUBSET itens por lado).
    MAX_SUBSET = 6   # evita explosão combinatória em lotes grandes

    def _subsets(items, max_size):
        """Gera todos os subconjuntos não-vazios de tamanho ≤ max_size."""
        from itertools import combinations
        for size in range(1, min(max_size, len(items)) + 1):
            yield from combinations(items, size)

    deb_pend3  = deb[deb['_STATUS'] == 'PENDENTE'].copy()
    cred_pend3 = cred[cred['_STATUS'] == 'PENDENTE'].copy()

    if ignorar_loja:
        # Sem agrupamento por loja: trata tudo como um único "grupo universal"
        lojas_iter = [('__ALL__', slice(None), slice(None))]
    else:
        lojas = deb_pend3['LJ_DEB'].dropna().unique().tolist()
        lojas_sem = [None] if deb_pend3['LJ_DEB'].isna().any() else []
        lojas_iter = [(loja, None, None) for loja in list(lojas) + lojas_sem]

    for loja_entry in lojas_iter:
        loja = loja_entry[0]
        encontrou = True
        while encontrou:           # repete enquanto achar grupos nesta loja
            encontrou = False

            if loja == '__ALL__':
                debs_loja  = deb_pend3[deb_pend3['_STATUS'] == 'PENDENTE']
                creds_loja = cred_pend3[cred_pend3['_STATUS'] == 'PENDENTE']
            elif loja is not None:
                mask_d = deb_pend3['LJ_DEB'] == loja
                mask_c = cred_pend3['LJ_NUM'] == loja
                debs_loja  = deb_pend3[mask_d & (deb_pend3['_STATUS'] == 'PENDENTE')]
                creds_loja = cred_pend3[mask_c & (cred_pend3['_STATUS'] == 'PENDENTE')]
            else:
                mask_d = deb_pend3['LJ_DEB'].isna()
                mask_c = cred_pend3['LJ_NUM'].isna()
                debs_loja  = deb_pend3[mask_d & (deb_pend3['_STATUS'] == 'PENDENTE')]
                creds_loja = cred_pend3[mask_c & (cred_pend3['_STATUS'] == 'PENDENTE')]

            if debs_loja.empty or creds_loja.empty:
                break

            # Âncora: itera por cada débito pendente e define a janela de datas
            for _, drow in debs_loja.sort_values('DATA').iterrows():
                if drow['_STATUS'] == 'CONCILIADO':
                    continue
                data_ref = drow['DATA'].date()

                # Candidatos dentro da janela de dias
                cands_d = debs_loja[
                    debs_loja['DATA'].apply(
                        lambda d: abs((d.date() - data_ref).days)) <= janela_dias
                ][['_ID', 'VALOR_ORIG']].to_dict('records')

                cands_c = creds_loja[
                    creds_loja['DATA'].apply(
                        lambda d: abs((d.date() - data_ref).days)) <= janela_dias
                ][['_ID', 'VALOR_ORIG']].to_dict('records')

                if not cands_d or not cands_c:
                    continue

                melhor = None          # (ids_d, ids_c, diferença)
                melhor_diff = MARGEM_ERRO + 1

                # Busca subconjunto de débitos × subconjunto de créditos
                for sub_d in _subsets(cands_d, MAX_SUBSET):
                    soma_d = round(sum(r['VALOR_ORIG'] for r in sub_d), 2)
                    for sub_c in _subsets(cands_c, MAX_SUBSET):
                        soma_c = round(sum(r['VALOR_ORIG'] for r in sub_c), 2)
                        diff = abs(soma_d - soma_c)
                        if diff <= MARGEM_ERRO and diff < melhor_diff:
                            melhor = (
                                [r['_ID'] for r in sub_d],
                                [r['_ID'] for r in sub_c],
                                diff,
                            )
                            melhor_diff = diff
                            if diff == 0.0:
                                break   # perfeito, não precisa continuar
                    if melhor and melhor_diff == 0.0:
                        break

                if melhor:
                    ids_d, ids_c, _ = melhor
                    deb_pend3.loc[deb_pend3['_ID'].isin(ids_d), '_STATUS']  = 'CONCILIADO'
                    cred_pend3.loc[cred_pend3['_ID'].isin(ids_c), '_STATUS'] = 'CONCILIADO'
                    novo_grupo(ids_d, ids_c, 'AUTO_MxN')
                    encontrou = True
                    break   # reinicia o while para esta loja com listas atualizadas

    return grupos


# ══════════════════════════════════════════════════════════════
# EXPORTAÇÃO XLSX
# ══════════════════════════════════════════════════════════════

THIN  = Side(style='thin', color='CCCCCC')
BORDA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _hdr(ws, row, cols, fill_hex):
    fill = PatternFill("solid", fgColor=fill_hex)
    for c, t in enumerate(cols, 1):
        cell = ws.cell(row=row, column=c, value=t)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDA


def _drow(ws, row, values, fill_hex=None):
    fill = PatternFill("solid", fgColor=fill_hex) if fill_hex else None
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.border = BORDA
        cell.alignment = Alignment(vertical='center')
        if fill:
            cell.fill = fill
        if isinstance(v, float):
            cell.number_format = '#,##0.00'


def _autofit(ws):
    for col in ws.columns:
        w = max((len(str(c.value or '')) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 4, 50)


def exportar_xlsx(deb, cred, grupos, dest_path):
    wb = openpyxl.Workbook()

    def _get(row, *keys, default=''):
        """Tenta várias chaves (para compatibilidade legado/novo modelo)."""
        for k in keys:
            v = row.get(k)
            if v is not None and str(v).strip() not in ('', 'nan', 'None'):
                return v
        return default

    # CONCILIADOS
    ws1 = wb.active
    ws1.title = "CONCILIADOS"
    _hdr(ws1, 1, ['GRUPO', 'MÉTODO', 'TIPO', 'DATA', 'FILIAL', 'DOC/ID',
                  'HISTÓRICO', 'RAZÃO SOCIAL', 'CONTA_PARTIDA / LJ', 'VALOR (R$)'], '185FA5')
    row = 2
    for g in grupos:
        for iid in g['deb']:
            r = deb[deb['_ID'] == iid].iloc[0]
            lj_info = str(_get(r, 'CONTA_PARTIDA') or '')
            _drow(ws1, row, [
                g['gid'], g['metodo'], 'DÉBITO',
                r['DATA'].strftime('%d/%m/%Y'),
                str(_get(r, 'FILIAL')),
                str(_get(r, 'DOC_RNO')),
                str(_get(r, 'HISTORICO')),
                str(_get(r, 'RAZAO_SOCIAL')),
                lj_info,
                r['VALOR_ORIG'],
            ], 'DDEEFF')
            row += 1
        for iid in g['cred']:
            r = cred[cred['_ID'] == iid].iloc[0]
            lj_info = f"LJ {r.get('LJ_NUM', '')}" if r.get('LJ_NUM') else ''
            _drow(ws1, row, [
                g['gid'], g['metodo'], 'CRÉDITO',
                r['DATA'].strftime('%d/%m/%Y'),
                str(_get(r, 'FILIAL')),
                str(_get(r, 'DOC_RNO')),
                str(_get(r, 'HISTORICO')),
                str(_get(r, 'RAZAO_SOCIAL')),
                lj_info,
                r['VALOR_ORIG'],
            ], 'DDEEDD')
            row += 1
    _autofit(ws1)

    # DÉBITOS PENDENTES
    ws2 = wb.create_sheet("DEBITOS_PENDENTES")
    _hdr(ws2, 1, ['DATA', 'FILIAL', 'DOC_RNO', 'HISTÓRICO', 'RAZÃO SOCIAL',
                  'CONTA_PARTIDA', 'LOJA', 'VOUCHER', 'VALOR (R$)'], 'BA7517')
    for r, (_, rec) in enumerate(deb[deb['_STATUS'] == 'PENDENTE'].iterrows(), 2):
        _drow(ws2, r, [
            rec['DATA'].strftime('%d/%m/%Y'),
            str(_get(rec, 'FILIAL')),
            str(_get(rec, 'DOC_RNO')),
            str(_get(rec, 'HISTORICO')),
            str(_get(rec, 'RAZAO_SOCIAL')),
            str(_get(rec, 'CONTA_PARTIDA')),
            str(rec.get('LJ_DEB', '') or ''),
            str(_get(rec, 'VOUCHER')),
            rec['VALOR_ORIG'],
        ], 'FFF8EE')
    _autofit(ws2)

    # CRÉDITOS PENDENTES
    ws3 = wb.create_sheet("CREDITOS_PENDENTES")
    _hdr(ws3, 1, ['DATA', 'FILIAL', 'DOC_RNO', 'HISTÓRICO', 'RAZÃO SOCIAL',
                  'COD_FORNECEDOR', 'LJ', 'VALOR (R$)'], '3B6D11')
    for r, (_, rec) in enumerate(cred[cred['_STATUS'] == 'PENDENTE'].iterrows(), 2):
        _drow(ws3, r, [
            rec['DATA'].strftime('%d/%m/%Y'),
            str(_get(rec, 'FILIAL')),
            str(_get(rec, 'DOC_RNO')),
            str(_get(rec, 'HISTORICO')),
            str(_get(rec, 'RAZAO_SOCIAL')),
            str(_get(rec, 'COD_FORNECEDOR')),
            str(rec.get('LJ_NUM', '') or ''),
            rec['VALOR_ORIG'],
        ], 'F0FBF0')
    _autofit(ws3)

    # RESUMO
    ws4 = wb.create_sheet("RESUMO")
    dc = deb[deb['_STATUS'] == 'CONCILIADO']
    cc = cred[cred['_STATUS'] == 'CONCILIADO']
    resumo = [
        ('TOTAL DÉBITOS (qtd)',       len(deb)),
        ('TOTAL CRÉDITOS (qtd)',      len(cred)),
        ('DÉBITOS CONCILIADOS',       len(dc)),
        ('CRÉDITOS CONCILIADOS',      len(cc)),
        ('DÉBITOS PENDENTES',         len(deb) - len(dc)),
        ('CRÉDITOS PENDENTES',        len(cred) - len(cc)),
        ('GRUPOS DE CONCILIAÇÃO',     len(grupos)),
        ('', ''),
        ('VALOR DÉBITO TOTAL (R$)',   deb['VALOR_ORIG'].sum()),
        ('VALOR CRÉDITO TOTAL (R$)',  cred['VALOR_ORIG'].sum()),
        ('VALOR CONCILIADO DÉB (R$)', dc['VALOR_ORIG'].sum()),
        ('VALOR CONCILIADO CRÉ (R$)', cc['VALOR_ORIG'].sum()),
        ('VALOR PENDENTE DÉB (R$)',
         deb[deb['_STATUS'] == 'PENDENTE']['VALOR_ORIG'].sum()),
        ('VALOR PENDENTE CRÉ (R$)',
         cred[cred['_STATUS'] == 'PENDENTE']['VALOR_ORIG'].sum()),
        ('', ''),
        ('TAXA CONCILIAÇÃO DÉB (%)',
         round(len(dc) / len(deb) * 100, 1) if len(deb) else 0),
        ('TAXA CONCILIAÇÃO CRÉ (%)',
         round(len(cc) / len(cred) * 100, 1) if len(cred) else 0),
        ('', ''),
        ('Gerado em', pd.Timestamp.now().strftime('%d/%m/%Y %H:%M')),
    ]
    ws4.column_dimensions['A'].width = 38
    ws4.column_dimensions['B'].width = 22
    _hdr(ws4, 1, ['MÉTRICA', 'VALOR'], '2C2C2A')
    for r, (k, v) in enumerate(resumo, 2):
        ck = ws4.cell(row=r, column=1, value=k)
        cv = ws4.cell(row=r, column=2, value=v)
        for cell in (ck, cv):
            cell.border = BORDA
            cell.alignment = Alignment(vertical='center')
        cv.alignment = Alignment(horizontal='right', vertical='center')
        if isinstance(v, float):
            cv.number_format = '#,##0.00'
    wb.save(dest_path)


# ══════════════════════════════════════════════════════════════
# SESSÃO — estado de uma conta e as ações sobre ele (antes dentro da tela Tk)
# ══════════════════════════════════════════════════════════════

def _agora() -> str:
    return datetime.now().strftime('%d/%m/%Y %H:%M')


def resumo(deb: pd.DataFrame, cred: pd.DataFrame) -> dict:
    """Números do painel: totais, conciliados, pendentes, valor conciliado (débitos) e taxas."""
    dc = deb[deb['_STATUS'] == 'CONCILIADO']
    cc = cred[cred['_STATUS'] == 'CONCILIADO']
    return {
        'total_deb': len(deb), 'total_cred': len(cred),
        'conc_deb': len(dc), 'conc_cred': len(cc),
        'pend_deb': len(deb) - len(dc), 'pend_cred': len(cred) - len(cc),
        'valor_conc': float(dc['VALOR_ORIG'].sum()),
        'taxa_deb': len(dc) / len(deb) * 100 if len(deb) else 0,
        'taxa_cred': len(cc) / len(cred) * 100 if len(cred) else 0,
    }


def soma_ids(df: pd.DataFrame, ids) -> float:
    return round(float(df[df['_ID'].isin(list(ids))]['VALOR_ORIG'].sum()), 2) if ids else 0.0


def selecao_fecha(deb, cred, sel_deb, sel_cred) -> bool:
    """Débitos e créditos selecionados batem dentro de ± MARGEM_ERRO."""
    return bool(sel_deb) and bool(sel_cred) and \
        abs(soma_ids(deb, sel_deb) - soma_ids(cred, sel_cred)) <= MARGEM_ERRO


def filtrar(df: pd.DataFrame, dia=None, status: str = "Todos", vmin=None, vmax=None) -> pd.DataFrame:
    """Filtros dos painéis: dia (None = todos os dias), status e faixa de valor; maior valor primeiro."""
    sub = df if dia is None else df[df['DATA'].dt.date == dia]
    if status == 'Pendente':
        sub = sub[sub['_STATUS'] == 'PENDENTE']
    elif status == 'Conciliado':
        sub = sub[sub['_STATUS'] == 'CONCILIADO']
    if vmin is not None:
        sub = sub[sub['VALOR_ORIG'] >= vmin]
    if vmax is not None:
        sub = sub[sub['VALOR_ORIG'] <= vmax]
    return sub.sort_values('VALOR_ORIG', ascending=False)


def parse_valor(txt: str):
    """'1234,56' ou '1234.56' (com ou sem R$) → float; vazio ou inválido → None."""
    txt = (txt or '').strip().replace('R$', '').strip()
    if not txt:
        return None
    if ',' in txt:
        txt = txt.replace('.', '').replace(',', '.')
    try:
        return float(txt)
    except ValueError:
        return None


class Sessao:
    """Uma conta (989, 1677…) carregada: razão, grupos e o perfil em que o progresso é salvo."""

    def __init__(self, conta: str):
        self.conta = conta
        self.deb = None
        self.cred = None
        self.grupos: list[dict] = []
        self.grupo_id_counter = 0
        self.perfil_atual = None
        self.perfil_slug = None
        self.arquivo_origem = None
        self.perfil_data_importacao = None

    @property
    def carregada(self) -> bool:
        return self.deb is not None and self.cred is not None

    def datas(self):
        """(datas dos débitos, datas dos créditos), ordenadas."""
        return (sorted(self.deb['DATA'].dt.date.unique()), sorted(self.cred['DATA'].dt.date.unique()))

    def resumo(self) -> dict:
        return resumo(self.deb, self.cred)

    def grupo(self, gid: str):
        return next((g for g in self.grupos if g['gid'] == gid), None)

    # ── importar / perfil ──
    def importar(self, path: str, nome_empresa: str | None) -> None:
        self.deb, self.cred = load_and_prepare(path)
        self.grupos = []
        self.grupo_id_counter = 0
        nome = (nome_empresa or '').strip()
        self.perfil_atual = nome or None
        self.perfil_slug = slug_perfil(nome) if nome else None
        self.perfil_data_importacao = _agora() if nome else None
        self.arquivo_origem = os.path.basename(path)

    def definir_perfil(self, nome: str) -> None:
        self.perfil_atual = nome.strip()
        self.perfil_slug = slug_perfil(self.perfil_atual)
        self.perfil_data_importacao = _agora()

    def salvar(self) -> str:
        """Grava o progresso no perfil (mesmo formato da tela antiga). Retorna a hora da gravação."""
        if not self.carregada:
            raise ValueError("Nenhum dado carregado.")
        if not self.perfil_atual:
            raise ValueError("Informe o nome da empresa para criar o perfil.")
        agora = _agora()
        dados = {
            'versao': 1, 'nome_empresa': self.perfil_atual, 'conta': self.conta,
            'arquivo_origem': self.arquivo_origem,
            'data_importacao': self.perfil_data_importacao or agora,
            'data_ultima_gravacao': agora,
            'deb': self.deb, 'cred': self.cred, 'grupos': self.grupos,
            'grupo_id_counter': self.grupo_id_counter,
        }
        with open(caminho_perfil(self.perfil_slug, self.conta), 'wb') as f:
            pickle.dump(dados, f)
        upsert_index({
            'slug': self.perfil_slug, 'conta': self.conta, 'nome_empresa': self.perfil_atual,
            'arquivo_origem': self.arquivo_origem, 'data_importacao': dados['data_importacao'],
            'data_ultima_gravacao': agora, 'n_deb': len(self.deb), 'n_cred': len(self.cred),
            'n_grupos': len(self.grupos),
        })
        return agora

    def carregar(self, entry: dict) -> None:
        conta = entry.get('conta', self.conta)
        caminho = caminho_perfil(entry['slug'], conta)
        if not os.path.exists(caminho):
            raise FileNotFoundError("Arquivo do perfil não foi encontrado no disco.")
        with open(caminho, 'rb') as f:
            dados = pickle.load(f)
        self.deb, self.cred = dados['deb'], dados['cred']
        self.grupos = dados.get('grupos', [])
        self.grupo_id_counter = dados.get('grupo_id_counter', len(self.grupos))
        self.perfil_atual = dados.get('nome_empresa', entry.get('nome_empresa'))
        self.perfil_slug = entry['slug']
        self.arquivo_origem = dados.get('arquivo_origem')
        self.perfil_data_importacao = dados.get('data_importacao')

    # ── conciliação ──
    def conciliar_tudo(self) -> list:
        """Conciliação automática (como o botão da tela antiga: ignora a loja)."""
        novos = auto_conciliar(self.deb, self.cred, ignorar_loja=True)
        for novo in novos:
            self.grupos.append(novo)
            self._ao_criar_grupo(novo)
        return novos

    def conciliar_selecao(self, sel_deb: list, sel_cred: list) -> dict:
        """Grupo manual. Levanta ValueError se faltar um lado ou se a diferença passar de ± MARGEM_ERRO."""
        if not sel_deb or not sel_cred:
            raise ValueError("Selecione ao menos um DÉBITO e um CRÉDITO.")
        val_d, val_c = soma_ids(self.deb, sel_deb), soma_ids(self.cred, sel_cred)
        if abs(val_d - val_c) > MARGEM_ERRO:
            raise ValueError(f"Débitos:  R$ {val_d:,.2f}\nCréditos: R$ {val_c:,.2f}\n\n"
                             f"Diferença de R$ {abs(val_d - val_c):,.2f} excede a margem de "
                             f"± R$ {MARGEM_ERRO:,.2f}.")
        self.grupo_id_counter += 1
        gid = f"M{self.grupo_id_counter:05d}"
        for df, ids in ((self.deb, sel_deb), (self.cred, sel_cred)):
            for iid in ids:
                i = df.index[df['_ID'] == iid][0]
                df.at[i, '_STATUS'] = 'CONCILIADO'
                df.at[i, '_GRUPO'] = gid
        novo = {'gid': gid, 'deb': list(sel_deb), 'cred': list(sel_cred), 'metodo': 'MANUAL'}
        self.grupos.append(novo)
        self._ao_criar_grupo(novo)
        return novo

    def desfazer(self, gid: str):
        grp = self.grupo(gid)
        if not grp:
            return None
        self._ao_desfazer_grupo(grp)
        for df, ids in ((self.deb, grp['deb']), (self.cred, grp['cred'])):
            for iid in ids:
                mask = df['_ID'] == iid
                if mask.any():
                    df.loc[mask, '_STATUS'] = 'PENDENTE'
                    df.loc[mask, '_GRUPO'] = None
        self.grupos = [g for g in self.grupos if g['gid'] != gid]
        return grp

    def exportar(self, path: str) -> None:
        exportar_xlsx(self.deb, self.cred, self.grupos, path)

    # ganchos do confronto
    def _ao_criar_grupo(self, grupo: dict) -> None:
        pass

    def _ao_desfazer_grupo(self, grupo: dict) -> None:
        pass


def ler_perfil(entry: dict, conta: str) -> dict:
    with open(caminho_perfil(entry['slug'], conta), 'rb') as f:
        return pickle.load(f)


def perfis_da_conta(conta: str) -> list:
    return sorted([e for e in carregar_index() if e.get('conta') == conta],
                  key=lambda e: e.get('nome_empresa', '').lower())


def excluir_perfil(entry: dict, conta: str) -> None:
    caminho = caminho_perfil(entry['slug'], entry.get('conta', conta))
    if os.path.exists(caminho):
        os.remove(caminho)
    remover_index(entry['slug'], entry.get('conta', conta))


class Confronto(Sessao):
    """Pendências das contas 989 e 1677 juntas. Cada grupo formado aqui vira um grupo CXnnnnn nas
    contas de origem (e é revertido nelas ao desfazer); salvar grava os dois perfis."""

    def __init__(self, entry989: dict, entry1677: dict):
        super().__init__('CONFRONTO')
        dados = {'989': ler_perfil(entry989, '989'), '1677': ler_perfil(entry1677, '1677')}
        entries = {'989': entry989, '1677': entry1677}
        self.fontes = {}
        for conta, d in dados.items():
            self.fontes[conta] = {
                'slug': entries[conta]['slug'],
                'nome': d.get('nome_empresa', entries[conta].get('nome_empresa')),
                'deb': d['deb'], 'cred': d['cred'], 'grupos': d.get('grupos', []),
                'grupo_id_counter': d.get('grupo_id_counter', 0),
                'arquivo_origem': d.get('arquivo_origem'), 'data_importacao': d.get('data_importacao'),
            }
        self.cx_counter = 0
        for conta in ('989', '1677'):
            for g in self.fontes[conta]['grupos']:
                gid = g.get('gid', '')
                if gid.startswith('CX'):
                    try:
                        self.cx_counter = max(self.cx_counter, int(gid[2:]))
                    except ValueError:
                        pass
        self.deb = self._pool('deb')
        self.cred = self._pool('cred')
        self.perfil_atual = (f"Confronto — {self.fontes['989']['nome']} (989) × "
                             f"{self.fontes['1677']['nome']} (1677)")

    def _pool(self, tipo: str) -> pd.DataFrame:
        frames = []
        for conta, fonte in self.fontes.items():
            df = fonte[tipo]
            pend = df[df['_STATUS'] == 'PENDENTE'].copy()
            pend['_ID_ORIG'] = pend['_ID']
            pend['_CONTA_ORIGEM'] = conta
            pend['_ID'] = conta + '_' + pend['_ID_ORIG'].astype(str)
            pend['_STATUS'] = 'PENDENTE'
            pend['_GRUPO'] = None
            frames.append(pend)
        if frames and any(len(f) for f in frames):
            return pd.concat(frames, ignore_index=True)
        return pd.DataFrame(columns=list(self.fontes['989'][tipo].columns) + ['_ID_ORIG', '_CONTA_ORIGEM'])

    def _ao_criar_grupo(self, grupo: dict) -> None:
        self.cx_counter += 1
        cx_gid = f"CX{self.cx_counter:05d}"
        grupo['gid_origem_manual'] = grupo['gid']
        grupo['gid'] = cx_gid
        for tipo, ids in (('deb', grupo['deb']), ('cred', grupo['cred'])):
            pool = self.deb if tipo == 'deb' else self.cred
            for iid in ids:
                row = pool[pool['_ID'] == iid]
                if row.empty:
                    continue
                conta_origem = row.iloc[0]['_CONTA_ORIGEM']
                id_orig = row.iloc[0]['_ID_ORIG']
                contraparte = '1677' if conta_origem == '989' else '989'
                fonte_df = self.fontes[conta_origem][tipo]
                m = fonte_df['_ID'] == id_orig
                if m.any():
                    fonte_df.loc[m, '_STATUS'] = 'CONCILIADO'
                    fonte_df.loc[m, '_GRUPO'] = cx_gid
                grupos_fonte = self.fontes[conta_origem]['grupos']
                entrada = next((g for g in grupos_fonte if g['gid'] == cx_gid), None)
                if entrada is None:
                    entrada = {'gid': cx_gid, 'deb': [], 'cred': [], 'metodo': f'CONFRONTO_{contraparte}',
                               'nota': f"Conciliado via Confronto de contas com a conta {contraparte}."}
                    grupos_fonte.append(entrada)
                entrada[tipo].append(id_orig)
        # os registros do confronto também passam a apontar para o grupo CX (para detalhe e desfazer)
        for df, ids in ((self.deb, grupo['deb']), (self.cred, grupo['cred'])):
            df.loc[df['_ID'].isin(ids), '_GRUPO'] = cx_gid

    def _ao_desfazer_grupo(self, grupo: dict) -> None:
        gid = grupo['gid']
        for tipo, ids in (('deb', grupo['deb']), ('cred', grupo['cred'])):
            pool = self.deb if tipo == 'deb' else self.cred
            for iid in ids:
                row = pool[pool['_ID'] == iid]
                if row.empty:
                    continue
                fonte_df = self.fontes[row.iloc[0]['_CONTA_ORIGEM']][tipo]
                m = fonte_df['_ID'] == row.iloc[0]['_ID_ORIG']
                fonte_df.loc[m, '_STATUS'] = 'PENDENTE'
                fonte_df.loc[m, '_GRUPO'] = None
        for conta in ('989', '1677'):
            self.fontes[conta]['grupos'] = [g for g in self.fontes[conta]['grupos'] if g['gid'] != gid]

    def salvar(self) -> str:
        """Atualiza os perfis das duas contas de origem."""
        agora = _agora()
        for conta, fonte in self.fontes.items():
            dados = {
                'versao': 1, 'nome_empresa': fonte['nome'], 'conta': conta,
                'arquivo_origem': fonte.get('arquivo_origem'),
                'data_importacao': fonte.get('data_importacao') or agora, 'data_ultima_gravacao': agora,
                'deb': fonte['deb'], 'cred': fonte['cred'], 'grupos': fonte['grupos'],
                'grupo_id_counter': fonte.get('grupo_id_counter', 0),
            }
            with open(caminho_perfil(fonte['slug'], conta), 'wb') as f:
                pickle.dump(dados, f)
            upsert_index({
                'slug': fonte['slug'], 'conta': conta, 'nome_empresa': fonte['nome'],
                'arquivo_origem': fonte.get('arquivo_origem'), 'data_importacao': dados['data_importacao'],
                'data_ultima_gravacao': agora, 'n_deb': len(fonte['deb']), 'n_cred': len(fonte['cred']),
                'n_grupos': len(fonte['grupos']),
            })
        return agora
