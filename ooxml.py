"""Funções básicas de OOXML compartilhadas pelos módulos que leem ou editam XML do XLSX."""
import io
import posixpath
import re
from xml.etree import ElementTree as ET

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_XML = "http://www.w3.org/XML/1998/namespace"


def _q(ns, nome):
    return f"{{{ns}}}{nome}"


def _xml_ler(conteudo):
    """Parseia XML registrando os prefixos originais antes da serialização."""
    for _, (prefixo, uri) in ET.iterparse(io.BytesIO(conteudo), events=("start-ns",)):
        try:
            ET.register_namespace(prefixo or "", uri)
        except ValueError:
            pass
    return ET.fromstring(conteudo)


def _xml_serializar(raiz, original=None):
    """Serializa preservando namespaces declarados mas citados em mc:Ignorable.

    ElementTree remove declarações não referenciadas por tags/atributos, mesmo
    quando os prefixos continuam listados no atributo mc:Ignorable. O Excel
    considera esse XML inválido; recolocamos todas as declarações do elemento raiz.
    """
    conteudo = ET.tostring(raiz, encoding="utf-8", xml_declaration=True)
    if not original:
        return conteudo
    original_bytes = original.encode("utf-8") if isinstance(original, str) else original
    original_abertura = re.search(rb"<[^!?][^>]*>", original_bytes)
    nova_abertura = re.search(rb"<[^!?][^>]*>", conteudo)
    if not original_abertura or not nova_abertura:
        return conteudo
    declaracoes = re.findall(
        rb"\sxmlns(?::([A-Za-z_][\w.:-]*))?=([\"'])(.*?)\2",
        original_abertura.group(0),
    )
    abertura = nova_abertura.group(0)
    prefixos_existentes = {
        prefixo.decode("ascii") if prefixo else ""
        for prefixo, _, _ in re.findall(
            rb"\sxmlns(?::([A-Za-z_][\w.:-]*))?=([\"'])(.*?)\2", abertura
        )
    }
    faltantes = []
    for prefixo, aspas, uri in declaracoes:
        nome = prefixo.decode("ascii") if prefixo else ""
        if nome in prefixos_existentes:
            continue
        chave = b"xmlns" + (b":" + prefixo if prefixo else b"")
        faltantes.append(b" " + chave + b"=" + aspas + uri + aspas)
        prefixos_existentes.add(nome)
    if not faltantes:
        return conteudo
    atualizado = abertura[:-1] + b"".join(faltantes) + b">"
    inicio, fim = nova_abertura.span()
    return conteudo[:inicio] + atualizado + conteudo[fim:]


def _caminho_relacionado(base, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), target))
