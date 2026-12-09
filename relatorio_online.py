"""Relatório mensal unificado: envia data, UF e valores para uma planilha do Drive.

Cada computador envia um registro mínimo por guia entregue. A planilha é
compartilhada (Google Sheets + Apps Script), então o relatório mensal geral
sai sem precisar abrir cada máquina. O relatório local continua existindo.

O que sai da máquina: id opaco (hash), data, UF, CT-e, valor da guia, valor
da mercadoria e valor do CT-e (lidos do XML do próprio CT-e), ambiente e o
nome do computador. Nunca saem certificado, senha, recibo ou linha digitável.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import socket
import threading
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime
from pathlib import Path

ARQUIVO = "relatorio_online.json"
TAMANHO_LOTE = 200
TIMEOUT = 60
_TRAVA = threading.Lock()


class ErroOnline(Exception):
    """Falha de configuração, conexão ou resposta do Web App."""


def _agora() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def carregar(pasta: str | Path) -> dict:
    caminho = Path(pasta) / ARQUIVO
    dados = {
        "ativo": False,
        "url": "",
        "token": "",
        "computador": socket.gethostname().split(".")[0],
        "enviados": [],
        "valores_enviados": False,
        "ultimo_envio": "",
        "ultimo_envio_dia": "",
    }
    try:
        bruto = json.loads(caminho.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        bruto = None
    if isinstance(bruto, dict):
        for chave in (
            "ativo",
            "url",
            "token",
            "computador",
            "valores_enviados",
            "ultimo_envio",
            "ultimo_envio_dia",
        ):
            if chave in bruto:
                dados[chave] = bruto[chave]
        if isinstance(bruto.get("enviados"), list):
            dados["enviados"] = [str(item) for item in bruto["enviados"]]
    dados["url"] = str(dados.get("url") or "").strip()
    dados["token"] = str(dados.get("token") or "").strip()
    dados["computador"] = str(dados.get("computador") or "").strip() or dados[
        "computador"
    ]
    dados["ativo"] = bool(dados.get("ativo"))
    dados["valores_enviados"] = bool(dados.get("valores_enviados"))
    return dados


def salvar(pasta: str | Path, dados: dict) -> None:
    caminho = Path(pasta) / ARQUIVO
    temporario = caminho.with_name(caminho.name + ".tmp")
    conteudo = json.dumps(dados, ensure_ascii=False, indent=2) + "\n"
    try:
        temporario.write_text(conteudo, encoding="utf-8")
        os.replace(temporario, caminho)
    except OSError as erro:
        raise ErroOnline(f"Não foi possível gravar {caminho.name}: {erro}") from erro
    finally:
        try:
            temporario.unlink()
        except OSError:
            pass


def configurado(dados: dict) -> bool:
    return bool(dados.get("ativo") and dados.get("url") and dados.get("token"))


def _numero(texto) -> float:
    valor = str(texto or "").strip().replace("R$", "").strip()
    if not valor:
        return 0.0
    if "," in valor:
        valor = valor.replace(".", "").replace(",", ".")
    try:
        return round(float(valor), 2)
    except ValueError:
        return 0.0


def _data(texto) -> str:
    """Data no formato AAAA-MM-DD (aceita ISO e datas do histórico)."""
    bruto = str(texto or "").strip()
    if not bruto:
        return ""
    try:
        return datetime.fromisoformat(bruto.replace("Z", "+00:00")).strftime("%Y-%m-%d")
    except ValueError:
        pass
    for formato in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y"):
        try:
            return datetime.strptime(bruto, formato).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return bruto[:10]


def _id(*partes) -> str:
    texto = "|".join(str(parte or "") for parte in partes)
    return hashlib.sha1(texto.encode("utf-8")).hexdigest()[:16]


def _cte_da_chave(chave: str) -> str:
    digitos = "".join(caractere for caractere in str(chave or "") if caractere.isdigit())
    if len(digitos) == 44:
        return str(int(digitos[25:34]))
    return ""


def valores_do_xml(caminho: Path | None) -> tuple[float, float]:
    """Valor da mercadoria (vCarga) e valor do CT-e (vTPrest); 0 quando ausente."""
    if not caminho:
        return 0.0, 0.0
    try:
        texto = Path(caminho).read_bytes().decode("utf-8", "replace")
    except OSError:
        return 0.0, 0.0

    def achar(tag: str) -> float:
        achado = re.search(rf"<{tag}>(\d+(?:\.\d+)?)</{tag}>", texto)
        return round(float(achado.group(1)), 2) if achado else 0.0

    return achar("vCarga"), achar("vTPrest")


def xmls_por_cte(dados_dir: Path) -> dict[str, Path]:
    mapa: dict[str, Path] = {}
    for arquivo in Path(dados_dir, "xmls").glob("*.xml"):
        nome = arquivo.stem
        if len(nome) == 44 and nome.isdigit():
            mapa[nome[25:34]] = arquivo
    return mapa


def registros_locais(
    indice_path: str | Path | None,
    dados_dir: str | Path,
    computador: str,
) -> list[dict]:
    """Lê o índice do WS e as guias dos portais e monta os registros mínimos."""
    registros: list[dict] = []
    xmls = xmls_por_cte(Path(dados_dir))
    vistos_indice: set[tuple[str, str, str]] = set()
    indice_path = Path(indice_path) if indice_path else None
    if indice_path is not None:
        try:
            bruto = json.loads(indice_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            bruto = None
        if isinstance(bruto, dict):
            for item in bruto.values():
                if not isinstance(item, dict):
                    continue
                ambiente = str(item.get("ambiente") or "1")
                if ambiente != "1":
                    # Guias de homologação não entram em nenhum relatório.
                    continue
                uf = str(item.get("uf") or "").strip()
                data = _data(item.get("emitida_em"))
                valor = _numero(item.get("valor"))
                if not uf or not data or valor <= 0:
                    continue
                chave = str(item.get("chave") or "")
                cte = _cte_da_chave(chave) or str(item.get("cte") or "")
                if item.get("valor_mercadoria"):
                    mercadoria = _numero(item.get("valor_mercadoria"))
                    valor_cte = _numero(item.get("valor_cte"))
                else:
                    # Registro antigo: os valores vêm do XML do próprio CT-e.
                    mercadoria, valor_cte = valores_do_xml(
                        xmls.get(cte.zfill(9)) if cte else None
                    )
                registros.append(
                    {
                        "id": _id(
                            "ws",
                            ambiente,
                            chave or item.get("numero_controle"),
                            item.get("recibo"),
                        ),
                        "data": data,
                        "uf": uf,
                        "cte": cte,
                        "valor": valor,
                        "valor_mercadoria": mercadoria,
                        "valor_cte": valor_cte,
                        "ambiente": ambiente,
                        "computador": computador,
                    }
                )
                vistos_indice.add((uf, cte, str(data)[:10]))

    portal_path = Path(dados_dir) / "portal" / "emitidas.json"
    try:
        portal = json.loads(portal_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        portal = None
    if isinstance(portal, list):
        for item in portal:
            if not isinstance(item, dict):
                continue
            uf = str(item.get("uf") or "").strip()
            data = _data(item.get("data_hora"))
            valor = _numero(item.get("valor"))
            if not uf or not data or valor <= 0:
                continue
            cte = str(item.get("cte") or "")
            if (uf, cte, str(data)[:10]) in vistos_indice:
                continue
            if item.get("valor_mercadoria"):
                mercadoria = _numero(item.get("valor_mercadoria"))
                valor_cte = _numero(item.get("valor_cte"))
            elif item.get("xml"):
                mercadoria, valor_cte = valores_do_xml(item.get("xml"))
            else:
                mercadoria, valor_cte = valores_do_xml(
                    xmls.get(cte.zfill(9)) if cte else None
                )
            registros.append(
                {
                    "id": _id("portal", uf, cte, item.get("data_hora"), valor),
                    "data": data,
                    "uf": uf,
                    "cte": cte,
                    "valor": valor,
                    "valor_mercadoria": mercadoria,
                    "valor_cte": valor_cte,
                    "ambiente": "1",
                    "computador": computador,
                }
            )
    return registros


def pendentes(registros: list[dict], dados: dict) -> list[dict]:
    enviados = set(dados.get("enviados") or [])
    vistos: set[str] = set()
    novos: list[dict] = []
    for registro in registros:
        identificador = registro["id"]
        if identificador in enviados or identificador in vistos:
            continue
        vistos.add(identificador)
        novos.append(registro)
    return novos


def _abrir(url: str, corpo: bytes | None = None) -> dict:
    pedido = urllib.request.Request(
        url,
        data=corpo,
        headers={
            "Content-Type": "application/json; charset=utf-8",
            "Accept": "application/json",
            "User-Agent": "GNRE-Emissor",
        },
    )
    try:
        with urllib.request.urlopen(pedido, timeout=TIMEOUT) as resposta:
            texto = resposta.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as erro:
        raise ErroOnline(f"Web App respondeu HTTP {erro.code}") from erro
    except (urllib.error.URLError, OSError) as erro:
        raise ErroOnline(f"Sem conexão com o Web App: {erro}") from erro
    try:
        retorno = json.loads(texto)
    except ValueError as erro:
        raise ErroOnline(
            "O Web App respondeu fora do formato esperado; confira se a URL "
            "é a implantação /exec do Apps Script."
        ) from erro
    if not isinstance(retorno, dict):
        raise ErroOnline("Resposta inesperada do Web App.")
    if not retorno.get("ok"):
        raise ErroOnline(str(retorno.get("erro") or "Web App recusou o pedido."))
    return retorno


def _enviar_lote(dados: dict, registros: list[dict]) -> tuple[int, int, str]:
    corpo = json.dumps(
        {"token": dados["token"], "registros": registros}, ensure_ascii=False
    ).encode("utf-8")
    retorno = _abrir(dados["url"], corpo)
    return (
        int(retorno.get("inseridos") or 0),
        int(retorno.get("ignorados") or 0),
        str(retorno.get("planilha") or ""),
    )


def sincronizar(
    pasta: str | Path,
    indice_path,
    dados_dir,
    somente_anteriores: bool = False,
) -> dict:
    """Envia os registros ainda não enviados; seguro para chamar a cada guia.

    Com ``somente_anteriores`` (envio diário) ficam para depois as guias de
    hoje: a virada do dia manda o dia anterior, como o usuário pediu.
    """
    dados = carregar(pasta)
    resumo = {
        "enviados": 0,
        "ignorados": 0,
        "pendentes": 0,
        "adiados": 0,
        "planilha": "",
        "erro": "",
    }
    if not configurado(dados):
        resumo["erro"] = "Relatório online não configurado."
        return resumo
    if not _TRAVA.acquire(blocking=False):
        resumo["erro"] = "Sincronização já em andamento."
        return resumo
    try:
        registros = registros_locais(indice_path, dados_dir, dados["computador"])
        if dados.get("valores_enviados"):
            todos = pendentes(registros, dados)
        else:
            # Primeira execução com as colunas novas: reenvia tudo uma vez,
            # a planilha atualiza as linhas existentes sem duplicar.
            vistos: set[str] = set()
            todos = []
            for registro in registros:
                if registro["id"] in vistos:
                    continue
                vistos.add(registro["id"])
                todos.append(registro)
        if somente_anteriores and dados.get("valores_enviados"):
            hoje = date.today().isoformat()
            novos = [registro for registro in todos if registro["data"] < hoje]
            resumo["adiados"] = len(todos) - len(novos)
        else:
            novos = todos
        resumo["pendentes"] = len(novos)
        enviados: list[str] = []
        planilha = ""
        for inicio in range(0, len(novos), TAMANHO_LOTE):
            lote = novos[inicio : inicio + TAMANHO_LOTE]
            inseridos, ignorados, planilha = _enviar_lote(dados, lote)
            resumo["enviados"] += inseridos
            resumo["ignorados"] += ignorados
            enviados.extend(registro["id"] for registro in lote)
        if enviados:
            dados["enviados"] = list(dict.fromkeys([*dados["enviados"], *enviados]))
            dados["valores_enviados"] = True
            dados["ultimo_envio"] = _agora()
            salvar(pasta, dados)
        resumo["planilha"] = planilha
        resumo["pendentes"] = max(0, resumo["pendentes"] - len(enviados))
        return resumo
    finally:
        _TRAVA.release()


def marcar_envio_diario(pasta: str | Path) -> None:
    """Registra que o envio automático do dia já foi feito."""
    dados = carregar(pasta)
    dados["ultimo_envio_dia"] = date.today().isoformat()
    salvar(pasta, dados)


def exportar_config(pasta: str | Path, destino: str | Path) -> None:
    """Gera o arquivo para levar a configuração a outro computador.

    O nome do computador não vai no arquivo: cada máquina mantém o seu.
    """
    dados = carregar(pasta)
    if not configurado(dados):
        raise ErroOnline(
            "Configure o relatório online e teste antes de exportar."
        )
    conteudo = {
        "formato": "gnre-relatorio-online",
        "versao": 1,
        "url": dados["url"],
        "token": dados["token"],
        "ativo": True,
    }
    caminho = Path(destino)
    try:
        caminho.write_text(
            json.dumps(conteudo, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    except OSError as erro:
        raise ErroOnline(f"Não foi possível gravar {caminho}: {erro}") from erro


def importar_config(origem: str | Path, pasta: str | Path) -> dict:
    """Lê o arquivo de configuração e ativa o relatório nesta máquina."""
    caminho = Path(origem)
    try:
        bruto = json.loads(caminho.read_text(encoding="utf-8"))
    except (OSError, ValueError) as erro:
        raise ErroOnline(f"Arquivo de configuração inválido: {erro}") from erro
    if not isinstance(bruto, dict) or bruto.get("formato") != "gnre-relatorio-online":
        raise ErroOnline(
            "Este arquivo não é a configuração do relatório online "
            "(exporte pelo menu Relatório mensal (online))."
        )
    url = str(bruto.get("url") or "").strip()
    token = str(bruto.get("token") or "").strip()
    if not url.lower().startswith(("https://", "http://")) or len(token) < 6:
        raise ErroOnline("Arquivo de configuração incompleto (URL/token).")
    dados = carregar(pasta)
    dados.update({"url": url, "token": token, "ativo": True})
    salvar(pasta, dados)
    return dados


def _montar_url(base: str, parametros: dict) -> str:
    separador = "&" if "?" in base else "?"
    consulta = urllib.parse.urlencode(parametros)
    return f"{base}{separador}{consulta}"


def baixar(
    pasta: str | Path, de: str, ate: str, ambiente: str = "1"
) -> tuple[list[dict], dict]:
    """Busca as guias do período na planilha online (todas as máquinas)."""
    dados = carregar(pasta)
    if not configurado(dados):
        raise ErroOnline(
            "Relatório online não configurado. Preencha URL e token em "
            "'Relatório mensal (online)'."
        )
    parametros = {
        "token": dados["token"],
        "acao": "relatorio",
        "de": de,
        "ate": ate,
    }
    if ambiente:
        parametros["ambiente"] = ambiente
    retorno = _abrir(_montar_url(dados["url"], parametros))
    registros = retorno.get("registros")
    if not isinstance(registros, list):
        raise ErroOnline("O Web App não devolveu os registros.")
    limpos: list[dict] = []
    for item in registros:
        if not isinstance(item, dict):
            continue
        limpos.append(
            {
                "id": str(item.get("id") or ""),
                "data": _data(item.get("data")),
                "uf": str(item.get("uf") or ""),
                "cte": str(item.get("cte") or ""),
                "valor": _numero(item.get("valor")),
                "valor_mercadoria": _numero(item.get("valor_mercadoria")),
                "valor_cte": _numero(item.get("valor_cte")),
                "ambiente": str(item.get("ambiente") or ""),
                "computador": str(item.get("computador") or ""),
            }
        )
    meta = {
        "planilha": str(retorno.get("planilha") or ""),
        "total": len(limpos),
    }
    return limpos, meta


def testar_conexao(pasta: str | Path) -> str:
    """Confere token/URL e devolve o endereço da planilha."""
    dados = carregar(pasta)
    if not configurado(dados):
        raise ErroOnline("Preencha e ative o relatório online primeiro.")
    retorno = _abrir(_montar_url(dados["url"], {"token": dados["token"], "acao": "ping"}))
    return str(retorno.get("planilha") or "")
