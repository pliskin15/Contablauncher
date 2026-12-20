"""
fiscal/xml_banco.py — banco compartilhado de XML (NF-e e CT-e) no Supabase.

Tabelas em tools/supabase_xml_fiscal.sql: xml_documentos (um XML por chave) e xml_cte_nfe (notas de
cada CT-e). Abastecido de dois jeitos:
  * a Consulta CT-e grava o que baixa da SEFAZ (CacheCompartilhado, origem 'sefaz');
  * qualquer usuário importa XMLs ou um ZIP de XMLs (importar_arquivos, origem 'arquivo').

Só entra XML com chave de 44 dígitos e DV certo e com protocolo de autorização (cStat 100/150) da
mesma chave. Isso barra arquivo incompleto ou de outro documento; não é conferência de assinatura.
"""
from __future__ import annotations

import os
import sqlite3
import zipfile
from pathlib import Path

from lxml import etree

from cte import dados as cte_dados
from fiscal import nfe_impostos as nfe

AUTORIZADO = ("100", "150")
LOTE = 100
RESUMO = ("chave, modelo, numero, serie, data_emissao, emitente_cnpj, emitente, destinatario_cnpj, "
          "destinatario, valor, status, frete, origem, enviado_por, criado_em")


class DocumentoRecusado(ValueError):
    pass


def _sb():
    from core.supabase_config import get_supabase
    return get_supabase()


def _raiz(xml: bytes):
    try:
        return etree.fromstring(xml, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
    except etree.XMLSyntaxError:
        raise DocumentoRecusado("não é um XML válido") from None


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _protocolo(raiz) -> tuple[str, str, str]:
    """(chave, cStat, nProt) do infProt do XML."""
    for el in raiz.iter():
        if _local(el) == "infProt":
            vals = {_local(f): (f.text or "").strip() for f in el}
            return vals.get("chNFe") or vals.get("chCTe") or "", vals.get("cStat", ""), vals.get("nProt", "")
    return "", "", ""


def ler_documento(xml: bytes, origem: str = "arquivo") -> dict:
    """XML → linha de xml_documentos (+ 'nfes' do CT-e). Levanta DocumentoRecusado com o motivo."""
    raiz = _raiz(xml)
    nomes = {_local(el) for el in raiz.iter()}
    ch_prot, c_stat, n_prot = _protocolo(raiz)
    if "infCte" in nomes:
        try:
            d = cte_dados.extrair_dados(raiz)
        except Exception as e:                       # noqa: BLE001
            raise DocumentoRecusado(f"CT-e ilegível ({e})") from None
        doc = {"chave": d["chave"], "modelo": "57", "numero": d["numero"], "serie": d["serie"],
               "data_emissao": d["data"][:10], "emitente_cnpj": d["emitente"]["doc"], "emitente": d["emitente"]["nome"],
               "destinatario_cnpj": d["destinatario"]["doc"], "destinatario": d["destinatario"]["nome"],
               "valor": nfe._num(d["valor"]), "frete": d["frete"], "nfes": [n["chave"] for n in d["notas"]]}
    elif "infNFe" in nomes:
        try:
            d = nfe.ler_nfe(raiz)
        except nfe.NFeErro as e:
            raise DocumentoRecusado(str(e)) from None
        doc = {"chave": d["chave"], "modelo": "55", "numero": d["numero"], "serie": d["serie"],
               "data_emissao": d["data_emissao"], "emitente_cnpj": d["emitente"]["cnpj"], "emitente": d["emitente"]["nome"],
               "destinatario_cnpj": d["destinatario"]["cnpj"], "destinatario": d["destinatario"]["nome"],
               "valor": round(d["totais"]["v_nf"], 2), "frete": "", "nfes": []}
        if doc["chave"][20:22] != "55":
            raise DocumentoRecusado("NFC-e e outros modelos não entram no banco (só NF-e modelo 55)")
    else:
        raise DocumentoRecusado("não é NF-e nem CT-e")
    if not cte_dados.dv_chave_ok(doc["chave"]):
        raise DocumentoRecusado("chave de acesso inválida (dígito verificador)")
    if not c_stat:
        raise DocumentoRecusado("sem protocolo de autorização (use o XML com protocolo, nfeProc/cteProc)")
    if ch_prot and ch_prot != doc["chave"]:
        raise DocumentoRecusado("o protocolo é de outra chave")
    if c_stat not in AUTORIZADO:
        raise DocumentoRecusado(f"não autorizado na SEFAZ (cStat {c_stat})")
    doc.update(protocolo=n_prot, status=c_stat, origem=origem,
               xml=xml.decode("utf-8", errors="replace") if isinstance(xml, bytes) else xml)
    return doc


def gravar(docs: list[dict], usuario: str, cliente=None) -> dict:
    """Grava em lotes pela função xml_gravar_documentos (cada lote numa transação)."""
    sb = cliente or _sb()
    total = {"salvos": 0, "repetidos": 0, "vinculos": 0}
    for i in range(0, len(docs), LOTE):
        r = sb.rpc("xml_gravar_documentos", {"p_docs": docs[i:i + LOTE], "p_usuario": usuario or ""}).execute().data
        for k in total:
            total[k] += int((r or {}).get(k, 0))
    return total


def _xmls_de(caminho: str):
    """(nome, bytes) de um .xml ou de cada .xml dentro de um .zip."""
    p = Path(caminho)
    if p.suffix.lower() == ".zip":
        with zipfile.ZipFile(p) as z:
            for info in z.infolist():
                if info.filename.lower().endswith(".xml") and not info.is_dir():
                    yield f"{p.name}/{info.filename}", z.read(info)
    else:
        yield p.name, p.read_bytes()


def importar_arquivos(caminhos: list[str], usuario: str, cliente=None, progresso=None) -> dict:
    """Lê os arquivos (XML ou ZIP), recusa os inválidos e grava o resto.
    Retorna {salvos, repetidos, vinculos, recusados: [(arquivo, motivo)]}."""
    docs, recusados, vistos = [], [], set()
    for caminho in caminhos:
        for nome, conteudo in _xmls_de(caminho):
            try:
                d = ler_documento(conteudo)
            except DocumentoRecusado as e:
                recusados.append((nome, str(e)))
                continue
            if d["chave"] not in vistos:
                vistos.add(d["chave"])
                docs.append(d)
            if progresso and len(docs) % 50 == 0:
                progresso(f"Lidos {len(docs)} XML…")
    r = gravar(docs, usuario, cliente) if docs else {"salvos": 0, "repetidos": 0, "vinculos": 0}
    return {**r, "recusados": recusados}


def obter_xml(chave: str, cliente=None) -> bytes | None:
    linhas = (cliente or _sb()).table("xml_documentos").select("xml").eq("chave", chave).limit(1).execute().data
    return linhas[0]["xml"].encode("utf-8") if linhas else None


def consultar(chave: str, cliente=None) -> dict:
    """Tudo que o banco sabe da chave:
    documento — a NF-e ou o CT-e (com xml), se estiver no banco
    ctes      — CT-es que transportam esta NF-e (com xml e 'notas')
    notas_cte — se a chave for de CT-e, as NF-e dele; notas_no_banco — as que estão no banco."""
    sb = cliente or _sb()
    doc = sb.table("xml_documentos").select(RESUMO + ", xml").eq("chave", chave).limit(1).execute().data
    ctes_ch = sorted({l["cte_chave"] for l in
                      sb.table("xml_cte_nfe").select("cte_chave").eq("nfe_chave", chave).execute().data or []})
    ctes = []
    if ctes_ch:
        linhas = sb.table("xml_documentos").select(RESUMO + ", xml").in_("chave", ctes_ch).execute().data or []
        notas = sb.table("xml_cte_nfe").select("cte_chave, nfe_chave").in_("cte_chave", ctes_ch).execute().data or []
        for c in linhas:
            c["notas"] = sorted(n["nfe_chave"] for n in notas if n["cte_chave"] == c["chave"])
            ctes.append(c)
    notas_cte = sorted(l["nfe_chave"] for l in
                       sb.table("xml_cte_nfe").select("nfe_chave").eq("cte_chave", chave).execute().data or [])
    no_banco = (sb.table("xml_documentos").select(RESUMO).in_("chave", notas_cte).execute().data or []
                if notas_cte else [])
    return {"documento": doc[0] if doc else None, "ctes": ctes, "notas_cte": notas_cte, "notas_no_banco": no_banco}


def frete_da_nfe(ctes: list[dict]) -> tuple[str | None, dict | None]:
    """Frete da NF-e pelos CT-es dela (FOB > CIF > Terceiro) e o CT-e que define esse frete."""
    f = nfe.frete_prioritario(c.get("frete") for c in ctes if c.get("frete"))
    escolhido = next((c for c in ctes if c.get("frete") == f), ctes[0] if ctes else None)
    return f, escolhido


def contagem(cliente=None) -> dict:
    return (cliente or _sb()).rpc("xml_contagem", {}).execute().data or {"nfe": 0, "cte": 0}


# ── cache da Consulta CT-e ligado ao banco ───────────────────────────────────

class CacheCompartilhado(cte_dados.Cache):
    """O cache local (SQLite) da Consulta CT-e, mais o banco compartilhado:
    * obter/obter_nfe: procura no PC e, se não houver, no banco (e guarda no PC);
    * o que é baixado da SEFAZ vai para o banco em enviar_pendentes(), inclusive o que já
      estava no cache deste PC antes do banco existir.
    Falha de rede no banco não atrapalha a consulta local (fica em `erro`)."""

    def __init__(self, caminho: str = cte_dados.DB_PATH, usuario: str = "", cliente=None):
        super().__init__(caminho)
        self.usuario, self._cliente, self.erro = usuario, cliente, ""
        with self._con() as con:
            con.execute("CREATE TABLE IF NOT EXISTS banco_enviado (chave TEXT PRIMARY KEY)")

    @property
    def sb(self):
        return self._cliente or _sb()

    def _do_banco(self, chave: str) -> bytes | None:
        try:
            xml = obter_xml(chave, self.sb)
        except Exception as e:                       # noqa: BLE001
            self.erro = f"banco de XML indisponível: {e}"
            return None
        if xml is not None:
            with self._con() as con:
                con.execute("INSERT OR IGNORE INTO banco_enviado VALUES (?)", (chave,))
        return xml

    def obter(self, chave: str) -> bytes | None:
        xml = super().obter(chave)
        if xml is None and chave[20:22] == "57":
            xml = self._do_banco(chave)
            if xml is not None:
                super().salvar(chave, xml, "")
        return xml

    def obter_nfe(self, chave: str) -> bytes | None:
        xml = super().obter_nfe(chave)
        if xml is None:
            xml = self._do_banco(chave)
            if xml is not None:
                super().salvar_nfe(chave, xml)
        return xml

    def pendentes(self) -> list[tuple[str, bytes]]:
        con = self._con()
        try:
            return con.execute(
                "SELECT chave, xml FROM cte WHERE chave NOT IN (SELECT chave FROM banco_enviado) "
                "UNION ALL SELECT chave, xml FROM nfe WHERE chave NOT IN (SELECT chave FROM banco_enviado)").fetchall()
        finally:
            con.close()

    def enviar_pendentes(self, progresso=None) -> dict:
        """Manda ao banco os XMLs do cache deste PC que ainda não foram enviados."""
        docs, marcar = [], []
        for chave, xml in self.pendentes():
            try:
                docs.append(ler_documento(bytes(xml), origem="sefaz"))
            except DocumentoRecusado:
                pass                                 # resumo, cancelado etc.: não vai, e não tenta de novo
            marcar.append(chave)
        r = {"salvos": 0, "repetidos": 0, "vinculos": 0}
        try:
            for i in range(0, len(docs), LOTE):
                if progresso:
                    progresso(f"Enviando ao banco compartilhado: {min(i + LOTE, len(docs))} de {len(docs)}…")
                parcial = gravar(docs[i:i + LOTE], self.usuario, self.sb)
                for k in r:
                    r[k] += parcial[k]
        except Exception as e:                       # noqa: BLE001
            self.erro = f"não foi possível enviar ao banco de XML: {e}"
            return {**r, "erro": self.erro}
        with self._con() as con:
            con.executemany("INSERT OR IGNORE INTO banco_enviado VALUES (?)", [(c,) for c in marcar])
        self.erro = ""
        return r


def cache_padrao(usuario: str = "") -> cte_dados.Cache:
    """Cache compartilhado quando há .env do Supabase; senão o cache local de sempre."""
    if not (os.getenv("SUPABASE_URL") and os.getenv("SUPABASE_ANON_KEY")):
        try:
            import core.supabase_config  # noqa: F401  (carrega o .env)
        except Exception:                            # noqa: BLE001
            pass
    if os.getenv("SUPABASE_URL") and os.getenv("SUPABASE_ANON_KEY"):
        try:
            return CacheCompartilhado(usuario=usuario)
        except sqlite3.Error:
            pass
    return cte_dados.Cache()
