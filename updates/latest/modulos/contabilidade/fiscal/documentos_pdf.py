"""
fiscal/documentos_pdf.py — DANFE (NF-e) e DACTE (CT-e) em PDF a partir do XML, feitos no próprio PC.

Veio do ZMP-Consultas (src/lib/danfe.ts e dacte.ts). Lá o DANFE era um HTML de uma página só (nota com
muitos itens ficava cortada) e o DACTE usava jsPDF + QR Code. Aqui os dois saem em PDF A4 retrato pelo
PyQt6 (QPdfWriter), que o Prisma já tem — nenhuma biblioteca nova:
  * várias folhas, com o cabeçalho (emitente, número, código de barras e chave) repetido em cada uma
    e "Folha x/y" (o PDF é montado duas vezes: a primeira só conta as folhas);
  * código de barras Code 128-C da chave;
  * tarja "SEM VALOR FISCAL" quando o XML não tem protocolo de autorização ou é de homologação.
Limitação: o DACTE não traz o QR Code (a chave e o código de barras permitem a consulta).

    gerar_danfe(xml, caminho)  /  gerar_dacte(xml, caminho)
"""
from __future__ import annotations

import re

from PyQt6.QtCore import QBuffer, QIODevice, QMarginsF, QRectF, Qt
from PyQt6.QtGui import QColor, QFont, QFontMetricsF, QGuiApplication, QPageSize, QPainter, QPdfWriter, QPen

from fiscal.nfe_impostos import _desc, _filho, _nome, _raiz, _todos, _txt

MARGEM, LARGURA, LIMITE = 7.0, 196.0, 289.0          # mm (A4 = 210 x 297)
RES = 300                                              # dpi do PDF
FONTE = "Arial"

# Code 128: larguras (barra, espaço, barra…) dos valores 0–106; o 106 (fim) tem 7 elementos.
_C128 = ("212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 221312 231212 112232 122132 "
         "122231 113222 123122 123221 223211 221132 221231 213212 223112 312131 311222 321122 321221 312212 "
         "322112 322211 212123 212321 232121 111323 131123 131321 112313 132113 132311 211313 231113 231311 "
         "112133 112331 132131 113123 113321 133121 313121 211331 231131 213113 213311 213131 311123 311321 "
         "331121 312113 312311 332111 314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 "
         "112412 122114 122411 142112 142211 241211 221114 413111 241112 134111 111242 121142 121241 114212 "
         "124112 124211 411212 421112 421211 212141 214121 412121 111143 111341 131141 114113 114311 411113 "
         "411311 113141 114131 311141 411131 211412 211214 211232 2331112").split()


def code128c(digitos: str) -> list[int]:
    """Larguras dos módulos (barra, espaço, barra…) do Code 128-C de uma sequência par de dígitos."""
    d = re.sub(r"\D", "", digitos)
    if not d or len(d) % 2:
        raise ValueError("Code 128-C precisa de uma quantidade par de dígitos")
    codigos = [105] + [int(d[i:i + 2]) for i in range(0, len(d), 2)]
    codigos.append(sum(c * (i or 1) for i, c in enumerate(codigos)) % 103)
    codigos.append(106)
    return [int(w) for c in codigos for w in _C128[c]]


# ── formatação ───────────────────────────────────────────────────────────────

def _n(v, casas: int = 2) -> str:
    try:
        x = float(v)
    except (TypeError, ValueError):
        return ""
    return f"{x:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _doc(v: str) -> str:
    d = re.sub(r"\D", "", v or "")
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return v or ""


def _cep(v: str) -> str:
    return f"{v[:5]}-{v[5:]}" if v and len(v) == 8 else (v or "")


def _data(v: str) -> str:
    return "/".join(reversed(v[:10].split("-"))) if v and len(v) >= 10 else ""


def _hora(v: str) -> str:
    return v[11:19] if v and len(v) >= 19 else ""


def _num_doc(v: str) -> str:
    s = (v or "").zfill(9)
    return f"{s[:3]}.{s[3:6]}.{s[6:9]}"


def _chave_fmt(c: str) -> str:
    return " ".join(c[i:i + 4] for i in range(0, len(c), 4))


def _j(sep: str, *partes) -> str:
    """Junta só as partes preenchidas (sem vírgula ou hífen solto quando falta dado no XML)."""
    return sep.join(str(p).strip() for p in partes if p and str(p).strip())


def _rs(v) -> str:
    t = _n(v)
    return f"R$ {t}" if t else "—"


def _quando(v: str) -> str:
    return _j(" ", _data(v), _hora(v))


def _cidade(e) -> str:
    return _j(" - ", _txt(e, "xMun"), _txt(e, "UF"))


def _end(e) -> str:
    if e is None:
        return ""
    partes = [_txt(e, "xLgr"), _txt(e, "nro"), _txt(e, "xCpl"), _txt(e, "xBairro")]
    return " - ".join(p for p in partes if p)


# ── desenho ──────────────────────────────────────────────────────────────────

_app = None


def _garantir_app() -> None:
    global _app
    if QGuiApplication.instance() is None:
        _app = QGuiApplication([])


class Folha:
    """Pintura em milímetros sobre um QPdfWriter (arquivo ou memória)."""

    def __init__(self, destino, titulo: str):
        _garantir_app()
        self.writer = QPdfWriter(destino)
        self.writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        self.writer.setPageMargins(QMarginsF(0, 0, 0, 0))
        self.writer.setResolution(RES)
        self.writer.setTitle(titulo)
        self.writer.setCreator("Prisma")
        self.p = QPainter(self.writer)
        self.paginas = 1
        self._fontes: dict = {}

    @staticmethod
    def u(mm: float) -> float:
        return mm * RES / 25.4

    def _rect(self, x, y, w, h) -> QRectF:
        return QRectF(self.u(x), self.u(y), self.u(w), self.u(h))

    def fonte(self, tam: float, negrito: bool = False) -> QFont:
        k = (tam, negrito)
        if k not in self._fontes:
            f = QFont(FONTE)
            f.setPointSizeF(tam)
            f.setBold(negrito)
            self._fontes[k] = f
        return self._fontes[k]

    def altura(self, texto: str, w: float, tam: float, negrito: bool = False) -> float:
        """Altura (mm) do texto quebrado na largura w."""
        if not texto:
            return 0.0
        fm = QFontMetricsF(self.fonte(tam, negrito), self.writer)
        r = fm.boundingRect(QRectF(0, 0, self.u(w), self.u(2000)), int(Qt.TextFlag.TextWordWrap), texto)
        return r.height() * 25.4 / RES

    def caixa(self, x, y, w, h, espessura: float = 0.15) -> None:
        self.p.setPen(QPen(QColor("#000"), self.u(espessura)))
        self.p.setBrush(Qt.BrushStyle.NoBrush)
        self.p.drawRect(self._rect(x, y, w, h))

    def texto(self, x, y, w, h, texto: str, tam: float = 7, negrito: bool = False, alinh: str = "l",
              v: str = "t", quebra: bool = True, cor: str = "#000") -> None:
        if not texto:
            return
        self.p.setFont(self.fonte(tam, negrito))
        self.p.setPen(QColor(cor))
        flags = {"l": Qt.AlignmentFlag.AlignLeft, "c": Qt.AlignmentFlag.AlignHCenter,
                 "r": Qt.AlignmentFlag.AlignRight}[alinh]
        flags |= {"t": Qt.AlignmentFlag.AlignTop, "m": Qt.AlignmentFlag.AlignVCenter,
                  "b": Qt.AlignmentFlag.AlignBottom}[v]
        r = self._rect(x, y, w, h)
        if quebra:
            self.p.drawText(r, int(flags) | int(Qt.TextFlag.TextWordWrap), texto)
        else:
            fm = QFontMetricsF(self.fonte(tam, negrito), self.writer)
            self.p.drawText(r, int(flags), fm.elidedText(texto, Qt.TextElideMode.ElideRight, r.width()))

    def campo(self, x, y, w, h, rotulo: str, valor: str, tam: float = 7.5, alinh: str = "l",
              negrito: bool = False, quebra: bool = False) -> None:
        """Caixa com rótulo pequeno em cima e o valor embaixo (padrão dos documentos fiscais)."""
        self.caixa(x, y, w, h)
        self.texto(x + 0.8, y + 0.4, w - 1.6, 2.2, rotulo.upper(), tam=4.8, quebra=False)
        self.texto(x + 0.8, y + 2.6, w - 1.6, h - 2.8, valor or "", tam=tam, negrito=negrito, alinh=alinh,
                   quebra=quebra)

    def altura_campo(self, w: float, valor: str, tam: float = 7.5) -> float:
        return 3.2 + max(self.altura(valor or " ", w - 1.6, tam), 3.0)

    def linha_tracejada(self, y: float) -> None:
        pen = QPen(QColor("#000"), self.u(0.15))
        pen.setStyle(Qt.PenStyle.DashLine)
        self.p.setPen(pen)
        self.p.drawLine(int(self.u(MARGEM)), int(self.u(y)), int(self.u(MARGEM + LARGURA)), int(self.u(y)))

    def barras(self, x, y, w, h, digitos: str) -> None:
        mods = code128c(digitos)
        passo = w / sum(mods)
        self.p.setPen(Qt.PenStyle.NoPen)
        self.p.setBrush(QColor("#000"))
        pos = x
        for i, m in enumerate(mods):
            if i % 2 == 0:
                self.p.drawRect(self._rect(pos, y, m * passo, h))
            pos += m * passo
        self.p.setBrush(Qt.BrushStyle.NoBrush)

    def tarja(self, texto: str) -> None:
        """Texto grande e claro na diagonal da folha."""
        self.p.save()
        self.p.translate(self.u(105), self.u(150))
        self.p.rotate(-35)
        self.p.setFont(self.fonte(40, True))
        self.p.setPen(QColor(200, 200, 200))
        self.p.drawText(QRectF(-self.u(150), -self.u(15), self.u(300), self.u(30)),
                        int(Qt.AlignmentFlag.AlignCenter), texto)
        self.p.restore()

    def nova_pagina(self) -> None:
        self.writer.newPage()
        self.paginas += 1

    def fechar(self) -> None:
        self.p.end()


def _duas_vezes(desenhar, caminho: str, titulo: str) -> int:
    """Monta em memória para saber o total de folhas e depois grava com 'Folha x/y' certo."""
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    f = Folha(buf, titulo)
    desenhar(f, None)
    total = f.paginas
    f.fechar()
    buf.close()
    f = Folha(caminho, titulo)
    desenhar(f, total)
    f.fechar()
    return total


# ── DANFE ────────────────────────────────────────────────────────────────────

_MOD_FRETE = {"0": "0-Por conta do Rem", "1": "1-Por conta do Dest", "2": "2-Por conta de Terc",
              "3": "3-Próprio Rem", "4": "4-Próprio Dest", "9": "9-Sem Frete"}

# (título, largura mm, alinhamento)
_COLS_ITENS = [("Código", 14, "l"), ("Descrição do produto / serviço", 49, "l"), ("NCM/SH", 13, "c"),
               ("O/CST", 8, "c"), ("CFOP", 8, "c"), ("UN", 8, "c"), ("Quant.", 14, "r"), ("Valor unit.", 14, "r"),
               ("Valor total", 15, "r"), ("B. cálc. ICMS", 14, "r"), ("Valor ICMS", 12, "r"), ("Valor IPI", 11, "r"),
               ("Alíq. ICMS", 8, "r"), ("Alíq. IPI", 8, "r")]
_TAM_ITEM = 6.0


def _situacao(raiz, ide) -> str | None:
    """Texto da tarja, ou None se o documento está autorizado em produção."""
    if _txt(ide, "tpAmb") == "2":
        return "HOMOLOGAÇÃO — SEM VALOR FISCAL"
    prot = _desc(raiz, "infProt")
    c_stat = _txt(prot, "cStat")
    if not c_stat:
        return "SEM VALOR FISCAL — SEM PROTOCOLO"
    if c_stat not in ("100", "150"):
        return f"NÃO AUTORIZADA ({c_stat})"
    return None


def _itens_danfe(inf) -> list[list[str]]:
    out = []
    for det in [f for f in inf if _nome(f) == "det"]:
        prod, imp = _filho(det, "prod"), _filho(det, "imposto")
        icms, ipi = _filho(imp, "ICMS"), _filho(imp, "IPI")
        desc = _txt(prod, "xProd")
        ad = _filho(det, "infAdProd")
        if ad is not None and (ad.text or "").strip():
            desc += "\n" + ad.text.strip()
        cst = _txt(icms, "CST") or _txt(icms, "CSOSN")
        out.append([_txt(prod, "cProd"), desc, _txt(prod, "NCM"), (_txt(icms, "orig") + cst) if cst else "",
                    _txt(prod, "CFOP"), _txt(prod, "uCom"), _n(_txt(prod, "qCom"), 4), _n(_txt(prod, "vUnCom"), 4),
                    _n(_txt(prod, "vProd")), _n(_txt(icms, "vBC")), _n(_txt(icms, "vICMS")), _n(_txt(ipi, "vIPI")),
                    _n(_txt(icms, "pICMS")), _n(_txt(ipi, "pIPI"))])
    return out


def gerar_danfe(xml, caminho: str) -> int:
    """Grava o DANFE da NF-e em PDF. Retorna o número de folhas."""
    raiz = _raiz(xml)
    inf = _desc(raiz, "infNFe") if _nome(raiz) != "infNFe" else raiz
    # o CT-e também tem <infNFe> (as notas que transporta): sem <ide> dentro não é NF-e
    if inf is None or _filho(inf, "ide") is None or _desc(raiz, "infCte") is not None:
        raise ValueError("Este XML não é de uma NF-e.")
    ide, emit, dest = _filho(inf, "ide"), _filho(inf, "emit"), _filho(inf, "dest")
    e_end, d_end = _filho(emit, "enderEmit"), _filho(dest, "enderDest")
    tot = _desc(_filho(inf, "total"), "ICMSTot")
    transp = _filho(inf, "transp")
    transporta, veic = _filho(transp, "transporta"), _filho(transp, "veicTransp")
    vol = _filho(transp, "vol")
    prot = _desc(raiz, "infProt")
    adic = _filho(inf, "infAdic")
    chave = re.sub(r"\D", "", inf.get("Id") or "")
    numero, serie = _num_doc(_txt(ide, "nNF")), _txt(ide, "serie").zfill(3)
    emissao = _txt(ide, "dhEmi") or _txt(ide, "dEmi")
    tarja = _situacao(raiz, ide)
    itens = _itens_danfe(inf)
    dups = _todos(_filho(inf, "cobr"), "dup")
    T = lambda n: _n(_txt(tot, n))                    # noqa: E731
    info_cpl = " | ".join(t for t in (_txt(adic, "infAdFisco"), _txt(adic, "infCpl")) if t)

    def cabecalho(f: Folha, y: float, folha: int, total) -> float:
        h = 34
        f.caixa(MARGEM, y, 78, h)
        f.texto(MARGEM + 1, y + 1, 76, 3, "IDENTIFICAÇÃO DO EMITENTE", tam=5, alinh="c")
        f.texto(MARGEM + 1, y + 5, 76, 10, _txt(emit, "xNome"), tam=9, negrito=True, alinh="c")
        end = [_j(" - ", _j(", ", _txt(e_end, "xLgr"), _txt(e_end, "nro")), _txt(e_end, "xCpl")),
               _j(" - ", _txt(e_end, "xBairro"), _cep(_txt(e_end, "CEP"))),
               _j("  ", _cidade(e_end), _j(" ", "Fone:" if _txt(e_end, "fone") else "", _txt(e_end, "fone")))]
        f.texto(MARGEM + 1, y + 16, 76, 17, "\n".join(l for l in end if l), tam=6.5, alinh="c")
        x = MARGEM + 78
        f.caixa(x, y, 34, h)
        f.texto(x, y + 1.5, 34, 5, "DANFE", tam=12, negrito=True, alinh="c")
        f.texto(x + 1, y + 7, 32, 5, "Documento Auxiliar da Nota Fiscal Eletrônica", tam=5.5, alinh="c")
        f.texto(x + 3, y + 13, 18, 6, "0 - ENTRADA\n1 - SAÍDA", tam=6)
        f.caixa(x + 23, y + 13, 7, 6)
        f.texto(x + 23, y + 13, 7, 6, _txt(ide, "tpNF"), tam=10, negrito=True, alinh="c", v="m")
        f.texto(x, y + 21, 34, 9, f"Nº {numero}\nSérie {serie}", tam=8, negrito=True, alinh="c")
        f.texto(x, y + 29.5, 34, 4, f"Folha {folha}/{total or '?'}", tam=6, alinh="c")
        x += 34
        w = LARGURA - 112
        f.caixa(x, y, w, h)
        if len(chave) == 44:
            f.barras(x + 4, y + 2, w - 8, 10, chave)
        f.campo(x, y + 13, w, 8, "Chave de acesso", _chave_fmt(chave), tam=8, alinh="c", negrito=True)
        f.texto(x + 1, y + 23, w - 2, 10, "Consulta de autenticidade no portal nacional da NF-e\n"
                "www.nfe.fazenda.gov.br/portal ou no site da Sefaz Autorizadora", tam=6.5, alinh="c")
        y += h
        protocolo = _j("  -  ", _txt(prot, "nProt"), _quando(_txt(prot, "dhRecbto")))
        f.campo(MARGEM, y, 118, 7, "Natureza da operação", _txt(ide, "natOp"), alinh="c")
        f.campo(MARGEM + 118, y, LARGURA - 118, 7, "Protocolo de autorização de uso", protocolo, alinh="c")
        y += 7
        for i, (rot, val) in enumerate((("Inscrição estadual", _txt(emit, "IE")),
                                        ("Inscrição estadual do subst. tribut.", _txt(emit, "IEST")),
                                        ("CNPJ / CPF", _doc(_txt(emit, "CNPJ") or _txt(emit, "CPF"))))):
            w3 = 65 if i < 2 else LARGURA - 130
            f.campo(MARGEM + 65 * i, y, w3, 7, rot, val, alinh="c")
        return y + 7

    def secao(f: Folha, y: float, titulo: str) -> float:
        f.texto(MARGEM, y + 0.4, LARGURA, 3, titulo, tam=5.5, negrito=True)
        return y + 3.2

    def linha(f: Folha, y: float, celulas, h: float = 7) -> float:
        x = MARGEM
        for rot, val, w, al in celulas:
            f.campo(x, y, w, h, rot, val, alinh=al)
            x += w
        return y + h

    def cabecalho_itens(f: Folha, y: float) -> float:
        x = MARGEM
        for tit, w, _al in _COLS_ITENS:
            f.caixa(x, y, w, 5)
            f.texto(x + 0.3, y + 0.3, w - 0.6, 4.4, tit.upper(), tam=4.6, alinh="c", v="m")
            x += w
        return y + 5

    def altura_item(f: Folha, it) -> float:
        return max(f.altura(v, w - 1, _TAM_ITEM) for v, (_t, w, _a) in zip(it, _COLS_ITENS)) + 1.0

    def desenhar(f: Folha, total) -> None:
        if tarja:
            f.tarja(tarja)
        y = MARGEM
        # canhoto
        f.caixa(MARGEM, y, 156, 9)
        f.texto(MARGEM + 1, y + 0.6, 154, 8, f"RECEBEMOS DE {_txt(emit, 'xNome')} OS PRODUTOS E/OU SERVIÇOS CONSTANTES "
                f"DA NOTA FISCAL ELETRÔNICA INDICADA AO LADO. EMISSÃO: {_data(emissao)}  VALOR TOTAL: R$ {T('vNF')}  "
                f"DESTINATÁRIO: {_txt(dest, 'xNome')}", tam=5.5)
        f.campo(MARGEM, y + 9, 40, 8, "Data de recebimento", "")
        f.campo(MARGEM + 40, y + 9, 116, 8, "Identificação e assinatura do recebedor", "")
        f.caixa(MARGEM + 156, y, 40, 17)
        f.texto(MARGEM + 156, y + 1, 40, 15, f"NF-e\nNº {numero}\nSérie {serie}", tam=9, negrito=True, alinh="c", v="m")
        f.linha_tracejada(y + 18.5)
        y = cabecalho(f, y + 20, 1, total)

        y = secao(f, y, "DESTINATÁRIO / REMETENTE")
        dh_sai = _txt(ide, "dhSaiEnt")
        y = linha(f, y, [("Nome / Razão social", _txt(dest, "xNome"), 110, "l"),
                         ("CNPJ / CPF", _doc(_txt(dest, "CNPJ") or _txt(dest, "CPF")), 50, "c"),
                         ("Data da emissão", _data(emissao), 36, "c")])
        y = linha(f, y, [("Endereço", _j(" - ", _j(", ", _txt(d_end, "xLgr"), _txt(d_end, "nro")), _txt(d_end, "xCpl")), 90, "l"),
                         ("Bairro / Distrito", _txt(d_end, "xBairro"), 46, "l"), ("CEP", _cep(_txt(d_end, "CEP")), 24, "c"),
                         ("Data da saída/entrada", _data(dh_sai), 36, "c")])
        y = linha(f, y, [("Município", _txt(d_end, "xMun"), 70, "l"), ("UF", _txt(d_end, "UF"), 10, "c"),
                         ("Fone / Fax", _txt(d_end, "fone"), 34, "l"), ("Inscrição estadual", _txt(dest, "IE"), 46, "c"),
                         ("Hora da saída/entrada", _hora(dh_sai), 36, "c")])

        if dups:
            y = secao(f, y, "FATURA / DUPLICATA")
            por_linha, w = 7, LARGURA / 7
            for i, d in enumerate(dups):
                if i and i % por_linha == 0:
                    y += 7
                x = MARGEM + (i % por_linha) * w
                f.caixa(x, y, w, 7)
                f.texto(x + 0.8, y + 0.4, w - 1.6, 6.4, f"Num.  {_txt(d, 'nDup')}\nVenc. {_data(_txt(d, 'dVenc'))}\n"
                        f"Valor R$ {_n(_txt(d, 'vDup'))}", tam=5.5)
            y += 7

        y = secao(f, y, "CÁLCULO DO IMPOSTO")
        w9 = LARGURA / 9
        for grupo in ((("Base de cálc. do ICMS", "vBC"), ("Valor do ICMS", "vICMS"), ("Base cálc. ICMS S.T.", "vBCST"),
                       ("Valor do ICMS subst.", "vST"), ("V. imp. importação", "vII"), ("V. ICMS UF remet.", "vICMSUFRemet"),
                       ("V. FCP UF dest.", "vFCPUFDest"), ("Valor do PIS", "vPIS"), ("V. total produtos", "vProd")),
                      (("Valor do frete", "vFrete"), ("Valor do seguro", "vSeg"), ("Desconto", "vDesc"),
                       ("Outras despesas", "vOutro"), ("Valor total IPI", "vIPI"), ("V. ICMS UF dest.", "vICMSUFDest"),
                       ("V. tot. tributos", "vTotTrib"), ("Valor da COFINS", "vCOFINS"), ("V. total da nota", "vNF"))):
            y = linha(f, y, [(r, T(k), w9, "r") for r, k in grupo])

        y = secao(f, y, "TRANSPORTADOR / VOLUMES TRANSPORTADOS")
        mf = _txt(transp, "modFrete")
        y = linha(f, y, [("Nome / Razão social", _txt(transporta, "xNome"), 62, "l"),
                         ("Frete", _MOD_FRETE.get(mf, mf), 30, "l"), ("Código ANTT", _txt(veic, "RNTC"), 22, "c"),
                         ("Placa do veículo", _txt(veic, "placa"), 22, "c"), ("UF", _txt(veic, "UF"), 10, "c"),
                         ("CNPJ / CPF", _doc(_txt(transporta, "CNPJ") or _txt(transporta, "CPF")), 50, "c")])
        y = linha(f, y, [("Endereço", _txt(transporta, "xEnder"), 92, "l"), ("Município", _txt(transporta, "xMun"), 44, "l"),
                         ("UF", _txt(transporta, "UF"), 10, "c"), ("Inscrição estadual", _txt(transporta, "IE"), 50, "c")])
        y = linha(f, y, [("Quantidade", _txt(vol, "qVol"), 22, "c"), ("Espécie", _txt(vol, "esp"), 34, "l"),
                         ("Marca", _txt(vol, "marca"), 34, "l"), ("Numeração", _txt(vol, "nVol"), 34, "l"),
                         ("Peso bruto", _n(_txt(vol, "pesoB"), 3) if _txt(vol, "pesoB") else "", 36, "r"),
                         ("Peso líquido", _n(_txt(vol, "pesoL"), 3) if _txt(vol, "pesoL") else "", 36, "r")])

        y = secao(f, y, "DADOS DOS PRODUTOS / SERVIÇOS")
        y = cabecalho_itens(f, y)
        folha = 1
        topo_itens = y
        for it in itens:
            h = altura_item(f, it)
            if y + h > LIMITE:
                f.caixa(MARGEM, topo_itens, LARGURA, y - topo_itens)
                f.nova_pagina()
                folha += 1
                if tarja:
                    f.tarja(tarja)
                y = cabecalho(f, MARGEM, folha, total)
                y = secao(f, y, "DADOS DOS PRODUTOS / SERVIÇOS (continuação)")
                y = cabecalho_itens(f, y)
                topo_itens = y
            x = MARGEM
            for v, (_t, w, al) in zip(it, _COLS_ITENS):
                f.p.setPen(QPen(QColor("#000"), f.u(0.1)))
                f.p.drawLine(int(f.u(x)), int(f.u(y)), int(f.u(x)), int(f.u(y + h)))
                f.texto(x + 0.5, y + 0.5, w - 1, h - 0.5, v, tam=_TAM_ITEM, alinh=al)
                x += w
            y += h
        f.caixa(MARGEM, topo_itens, LARGURA, y - topo_itens)

        h_adic = max(24.0, f.altura(info_cpl, 128, 6.5) + 5)
        if y + 3.2 + h_adic > LIMITE:
            f.nova_pagina()
            folha += 1
            if tarja:
                f.tarja(tarja)
            y = cabecalho(f, MARGEM, folha, total)
        y = secao(f, y, "DADOS ADICIONAIS")
        f.caixa(MARGEM, y, 130, h_adic)
        f.texto(MARGEM + 0.8, y + 0.4, 128, 2.5, "INFORMAÇÕES COMPLEMENTARES", tam=4.8)
        f.texto(MARGEM + 0.8, y + 3, 128, h_adic - 3, info_cpl, tam=6.5)
        f.campo(MARGEM + 130, y, LARGURA - 130, h_adic, "Reservado ao fisco", "")

    return _duas_vezes(desenhar, caminho, f"DANFE {numero} - Série {serie}")


# ── DACTE ────────────────────────────────────────────────────────────────────

_MODAL = {"01": "Rodoviário", "02": "Aéreo", "03": "Aquaviário", "04": "Ferroviário", "05": "Dutoviário",
          "06": "Multimodal"}
_TIPO_CTE = {"0": "Normal", "1": "Complemento de valores", "2": "Anulação", "3": "Substituto"}
_SERVICO = {"0": "Normal", "1": "Subcontratação", "2": "Redespacho", "3": "Redespacho intermediário",
            "4": "Serviço vinculado a multimodal"}
_UNIDADE = {"00": "m³", "01": "kg", "02": "t", "03": "un", "04": "litros", "05": "MMBTU"}
_TOMA = {"0": "Remetente", "1": "Expedidor", "2": "Recebedor", "3": "Destinatário", "4": "Outros"}


def _parte_cte(no) -> str:
    if no is None:
        return "—"
    end = next((f for f in no if _nome(f).startswith("ender")), None)
    cep = _cep(_txt(end, "CEP"))
    linhas = [_txt(no, "xNome") or "—", _end(end), _j("   ", _cidade(end), f"CEP {cep}" if cep else ""),
              _j("   ", f"CNPJ/CPF {_doc(_txt(no, 'CNPJ') or _txt(no, 'CPF')) or '—'}", f"IE {_txt(no, 'IE') or '—'}",
                 f"Fone {_txt(end, 'fone')}" if _txt(end, "fone") else "")]
    return "\n".join(l for l in linhas if l)


def gerar_dacte(xml, caminho: str) -> int:
    """Grava o DACTE do CT-e em PDF. Retorna o número de folhas."""
    from cte.dados import extrair_dados
    raiz = _raiz(xml)
    inf = _desc(raiz, "infCte") if _nome(raiz) != "infCte" else raiz
    if inf is None:
        raise ValueError("Este XML não é de um CT-e.")
    d = extrair_dados(raiz)
    ide, emit = _filho(inf, "ide"), _filho(inf, "emit")
    e_end = _filho(emit, "enderEmit")
    prot = _desc(raiz, "infProt")
    carga = _desc(inf, "infCarga")
    prest = _filho(inf, "vPrest")
    imp = _desc(_filho(inf, "imp"), "ICMS")
    toma4 = _filho(ide, "toma4")
    cod_toma = "4" if toma4 is not None else _txt(_filho(ide, "toma3"), "toma")
    tomador = toma4 if toma4 is not None else _filho(inf, {"0": "rem", "1": "exped", "2": "receb", "3": "dest"}.get(cod_toma, ""))
    chave = d["chave"]
    tarja = _situacao(raiz, ide)
    modal = _MODAL.get(_txt(ide, "modal"), _txt(ide, "modal") or "—")

    def cabecalho(f: Folha, y: float, folha: int, total) -> float:
        h = 36
        f.caixa(MARGEM, y, 66, h)
        f.texto(MARGEM + 1, y + 1.5, 64, 9, _txt(emit, "xNome"), tam=8.5, negrito=True, alinh="c")
        cep = _cep(_txt(e_end, "CEP"))
        linhas = [_end(e_end), _j("   ", _cidade(e_end), f"CEP {cep}" if cep else ""),
                  f"Fone {_txt(e_end, 'fone')}" if _txt(e_end, "fone") else "", f"CNPJ {_doc(_txt(emit, 'CNPJ'))}",
                  f"IE {_txt(emit, 'IE') or '—'}   RNTRC {_txt(inf, 'RNTRC') or '—'}"]
        f.texto(MARGEM + 1, y + 11, 64, 24, "\n".join(l for l in linhas if l), tam=6.5, alinh="c")
        x = MARGEM + 66
        f.caixa(x, y, 52, h)
        f.texto(x, y + 1.5, 52, 5, "DACTE", tam=12, negrito=True, alinh="c")
        f.texto(x + 1, y + 7, 50, 5, "Documento Auxiliar do Conhecimento de Transporte Eletrônico", tam=5.5, alinh="c")
        f.texto(x + 1, y + 13, 50, 20,
                f"Modelo 57   Série {d['serie']}   Nº {d['numero']}\nEmissão {_quando(d['data'])}\n"
                f"Modal {modal}\nFolha {folha}/{total or '?'}", tam=7, alinh="c")
        x += 52
        w = LARGURA - 118
        f.caixa(x, y, w, h)
        if len(chave) == 44:
            f.barras(x + 3, y + 2, w - 6, 11, chave)
        f.campo(x, y + 14, w, 8, "Chave de acesso", _chave_fmt(chave), tam=7.5, alinh="c", negrito=True)
        protocolo = _j("  ", _txt(prot, "nProt"), _quando(_txt(prot, "dhRecbto"))) or "—"
        f.campo(x, y + 22, w, 7, "Protocolo de autorização de uso", protocolo, alinh="c")
        f.texto(x + 1, y + 29.5, w - 2, 6, "Consulta de autenticidade: www.cte.fazenda.gov.br/portal", tam=6, alinh="c")
        return y + h

    estado = {"folha": 1}

    def linha(f: Folha, y: float, celulas, total, titulo: str | None = None, minimo: float = 7) -> float:
        """celulas = [(rótulo, valor, largura)], larguras somando LARGURA. Quebra de folha se não couber."""
        h = max([minimo] + [f.altura_campo(w, v, 7) for _r, v, w in celulas])
        extra = 3.2 if titulo else 0
        if y + extra + h > LIMITE:
            f.nova_pagina()
            estado["folha"] += 1
            if tarja:
                f.tarja(tarja)
            y = cabecalho(f, MARGEM, estado["folha"], total) + 1
        if titulo:
            f.texto(MARGEM, y + 0.4, LARGURA, 3, titulo, tam=5.5, negrito=True)
            y += 3.2
        x = MARGEM
        for rot, val, w in celulas:
            f.campo(x, y, w, h, rot, val, tam=7, quebra=True)
            x += w
        return y + h

    def em_linhas(celulas, por_linha):
        w = LARGURA / por_linha
        for i in range(0, len(celulas), por_linha):
            grupo = celulas[i:i + por_linha]
            yield [(r, v, w) for r, v in grupo] + ([("", "", w * (por_linha - len(grupo)))] if len(grupo) < por_linha else [])

    def desenhar(f: Folha, total) -> None:
        estado["folha"] = 1
        if tarja:
            f.tarja(tarja)
        y = cabecalho(f, MARGEM, 1, total) + 1
        L = LARGURA
        y = linha(f, y, [("Tipo do CT-e", _TIPO_CTE.get(_txt(ide, "tpCTe"), _txt(ide, "tpCTe")), L * .2),
                         ("Tipo do serviço", _SERVICO.get(_txt(ide, "tpServ"), _txt(ide, "tpServ")), L * .25),
                         ("Tomador do serviço", _TOMA.get(cod_toma, "—"), L * .2),
                         ("Frete", d["frete"] or "—", L * .15),
                         ("CT-e globalizado", "Sim" if _txt(ide, "indGlobalizado") == "1" else "Não", L * .2)], total)
        y = linha(f, y, [("CFOP - Natureza da prestação", f"{d['cfop']} - {d['natureza']}", L)], total)
        y = linha(f, y, [("Início da prestação", _j(" / ", _txt(ide, "xMunIni"), _txt(ide, "UFIni")) or "—", L / 2),
                         ("Término da prestação", _j(" / ", _txt(ide, "xMunFim"), _txt(ide, "UFFim")) or "—", L / 2)], total)
        y = linha(f, y, [("Remetente", _parte_cte(_filho(inf, "rem")), L / 2),
                         ("Destinatário", _parte_cte(_filho(inf, "dest")), L / 2)], total)
        if _filho(inf, "exped") is not None or _filho(inf, "receb") is not None:
            y = linha(f, y, [("Expedidor", _parte_cte(_filho(inf, "exped")), L / 2),
                             ("Recebedor", _parte_cte(_filho(inf, "receb")), L / 2)], total)
        y = linha(f, y, [("Tomador do serviço", _parte_cte(tomador), L)], total)
        y = linha(f, y, [("Produto predominante", _txt(carga, "proPred") or "—", L * .4),
                         ("Outras características da carga", _txt(carga, "xOutCat") or "—", L * .35),
                         ("Valor total da mercadoria", _rs(_txt(carga, "vCarga")), L * .25)], total)
        qtds = [(_txt(q, "tpMed") or "Quantidade", f"{_n(_txt(q, 'qCarga'), 4)} {_UNIDADE.get(_txt(q, 'cUnid'), _txt(q, 'cUnid'))}")
                for q in _todos(carga, "infQ")]
        for i, cel in enumerate(em_linhas(qtds, 5)):
            y = linha(f, y, cel, total, "QUANTIDADE DA CARGA" if i == 0 else None)
        comps = [(_txt(c, "xNome") or "Componente", _rs(_txt(c, "vComp"))) for c in _todos(prest, "Comp")]
        comps += [("Valor total do serviço", _rs(_txt(prest, "vTPrest"))), ("Valor a receber", _rs(_txt(prest, "vRec")))]
        for i, cel in enumerate(em_linhas(comps, 4)):
            y = linha(f, y, cel, total, "COMPONENTES DO VALOR DA PRESTAÇÃO DO SERVIÇO" if i == 0 else None)
        y = linha(f, y, [("Situação tributária", _txt(imp, "CST") or "—", L * .2),
                         ("Base de cálculo", _n(_txt(imp, "vBC")), L * .2), ("Alíquota ICMS", _n(_txt(imp, "pICMS")), L * .2),
                         ("Valor ICMS", _n(_txt(imp, "vICMS")), L * .2), ("% redução BC", _n(_txt(imp, "pRedBC")), L * .2)],
                  total, "INFORMAÇÕES RELATIVAS AO IMPOSTO")
        docs = [(f"NF-e {_num_doc(n['nota'])} / Série {n['serie']}", n["chave"]) for n in d["notas"]]
        docs += [(f"NF {_txt(n, 'nDoc')} / Série {_txt(n, 'serie')}", "Valor R$ " + _n(_txt(n, "vNF")))
                 for n in _todos(inf, "infNF")]
        docs += [(f"Outro documento {_txt(n, 'descOutros') or _txt(n, 'tpDoc')}", f"Nº {_txt(n, 'nDoc')}  Valor R$ {_n(_txt(n, 'vDocFisc'))}")
                 for n in _todos(inf, "infOutros")]
        if not docs:
            docs = [("Documentos", "Nenhum documento originário informado.")]
        for i, cel in enumerate(em_linhas(docs, 2)):
            y = linha(f, y, cel, total, f"DOCUMENTOS ORIGINÁRIOS ({len(d['notas'])} NF-e)" if i == 0 else None, minimo=6.5)
        obs = [_txt(inf, "xObs")] + [f"{o.get('xCampo', '')}: {_txt(o, 'xTexto')}" for o in _todos(inf, "ObsCont")]
        y = linha(f, y, [("Observações", "\n".join(o for o in obs if o) or "—", L)], total, minimo=12)
        y = linha(f, y, [("Uso exclusivo do emissor", _txt(inf, "infAdFisco") or "", L / 2), ("Reservado ao fisco", "", L / 2)],
                  total, minimo=12)
        linha(f, y + 2, [("Nome / RG / Assinatura do recebedor", "", L * .45), ("Chegada: data / hora", "", L * .2),
                         ("Saída: data / hora", "", L * .2), (f"CT-e {d['numero']}", f"Série {d['serie']}", L * .15)],
              total, "DECLARO QUE RECEBI OS VOLUMES DESTE CONHECIMENTO EM PERFEITO ESTADO", minimo=12)

    return _duas_vezes(desenhar, caminho, f"DACTE {d['numero']} - Série {d['serie']}")


def nome_arquivo(tipo: str, numero: str, serie: str) -> str:
    return f"{tipo}-{numero or 'documento'}-serie-{serie or '0'}.pdf"


def pasta_temporaria() -> str:
    import os
    import tempfile
    p = os.path.join(tempfile.gettempdir(), "Prisma-documentos")
    os.makedirs(p, exist_ok=True)
    return p

