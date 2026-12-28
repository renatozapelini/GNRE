"""Interface desktop do emissor de GNRE a partir do CT-e."""

from __future__ import annotations

import json
import os
import queue
import re
import shutil
import sys
import threading
import time
import tkinter as tk
import tkinter.font as tkfont
import webbrowser
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import ttkbootstrap as ttkb
from ttkbootstrap.style import ThemeDefinition

from calendario import vencimento_padrao
from certificado import carregar_certificado, limpar_sobras
from consulta_cte import DistribuicaoCTe
from edocs import (
    URL_PADRAO as EDOCS_URL,
    PortalEdocs,
    carregar_conta,
    numero_e_serie_da_chave,
    remover_conta,
    salvar_conta,
)
from gnre_api import (
    ClienteGNRE,
    ConfigGNRE,
    ErroIndiceCorrompido,
    ResultadoEmissao,
    atualizar_indice_guias,
    baixar_pdf_recibo,
    carregar_config,
    certificados_guardados,
    conferir_guias,
    detalhes_do_recibo,
    disponibilidade_uf,
    emitir_guia,
    guias_pagaveis,
    ler_indice_guias,
    numero_do_documento,
    resolver_contribuinte,
    salvar_certificado_config,
    senha_guardada,
    usar_certificado,
)
from leitor_cte import DadosCTe, ler_cte_xml, somente_digitos, validar_chave
import relatorio_online
from versao import NOME, VERSAO

try:
    import portal_guia
except Exception:  # o app GNRE continua funcionando sem o módulo de portais
    portal_guia = None

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
    RECURSOS = Path(getattr(sys, "_MEIPASS", BASE_DIR))
else:
    BASE_DIR = Path(__file__).resolve().parent
    RECURSOS = BASE_DIR


def _pasta_documentos() -> Path:
    """Documentos do usuário, respeitando a pasta redirecionada (OneDrive etc.)."""
    if sys.platform == "win32":
        try:
            import winreg

            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer"
                r"\User Shell Folders",
            ) as chave:
                valor, _ = winreg.QueryValueEx(chave, "Personal")
            caminho = Path(os.path.expandvars(str(valor)))
            if caminho.is_dir():
                return caminho
        except OSError:
            pass
    return Path.home() / "Documents"


def _pasta_utilizavel(pasta: Path) -> bool:
    """Confirma que a pasta aceita arquivos.

    Um junction/reparse point quebrado (OneDrive) passa em is_dir() e no
    mkdir(exist_ok=True), mas toda gravação falha com Errno 2. Só a escrita
    de uma sonda prova que a pasta serve.
    """
    sonda = pasta / ".escrita.tmp"
    try:
        pasta.mkdir(parents=True, exist_ok=True)
        sonda.write_text("ok", encoding="utf-8")
        return True
    except OSError:
        return False
    finally:
        try:
            sonda.unlink()
        except OSError:
            pass


def _pasta_dados() -> Path:
    """ConfGNRE utilizável: Documentos quando possível, senão LOCALAPPDATA.

    Em algumas máquinas a pasta Documentos é um atalho do OneDrive quebrado;
    criar pastas dentro dela falha com WinError 2. Nesse caso usamos a pasta
    local do usuário, que existe em qualquer Windows.
    """
    preferida = os.environ.get("GNRE_CONF_DIR")
    candidatas: list[Path] = []
    if preferida:
        candidatas.append(Path(preferida))
    candidatas.append(_pasta_documentos() / "ConfGNRE")
    local = os.environ.get("LOCALAPPDATA")
    if local:
        candidatas.append(Path(local) / "ConfGNRE")
    candidatas.append(Path.home() / "ConfGNRE")

    for pasta in candidatas:
        if _pasta_utilizavel(pasta):
            return pasta
    return candidatas[-1]


# Configuração, certificado, cache e guias ficam todos fora da área de trabalho.
DADOS_DIR = _pasta_dados().resolve()
# O robô dos portais usa a mesma pasta do app, em um subdiretório próprio.
os.environ.setdefault("BYPASSGUIA_DIR", str(DADOS_DIR / "portal"))
CONFIG_PATH = DADOS_DIR / "config.json"
LOG_PATH = DADOS_DIR / "emissor.log"
UI_STATE_PATH = DADOS_DIR / "ui_state.json"
ICONE_PATH = RECURSOS / "assets" / "gnre.ico"
ICONE_PNG = RECURSOS / "assets" / "gnre.png"
LOGO_PATH = RECURSOS / "assets" / "transreis_claro.png"

# Paleta clara seguindo o ERP Senior: branco, cinzas e o teal da marca.
FUNDO = "#EBECED"
CARTAO = "#F5F6F6"
LATERAL = "#F3F4F4"
ALCA = "#D9E8E8"
BORDA = "#DEDFE0"
TEXTO = "#1C1C1C"
TEXTO_SUAVE = "#6E6E6E"
ACENTO = "#009999"
ACENTO_CLARO = "#00B0B0"
ACENTO_ESCURO = "#007878"
SUCESSO = "#107C41"
ALERTA = "#9A6700"
PERIGO = "#B3261E"

# Campos de caminho do config.json; todos ficam relativos à pasta ConfGNRE.
CAMPOS_ARQUIVO = {
    "pfx_path": "TRANSREIS.pfx",
    "pasta_saida": "guias",
    "pasta_temporarios": "tmp",
    "arquivo_regras": "regras_uf.json",
    "cache_config": "cache",
    "schemas_dir": "schemas_gnre",
    "indice_guias": "guias_emitidas.json",
}


def _config_inicial() -> dict:
    return {
        "ambiente": "2",
        "timeout": 180,
        "tentativas": 24,
        "intervalo": 2,
        "verificar_ssl": True,
        "cache_horas": 168,
        "convenios": {},
        "contribuinte": {"papel": "emit"},
        **CAMPOS_ARQUIVO,
    }


def _trazer_para_dados(bruto: dict, config_antigo: Path) -> dict:
    for chave, padrao in CAMPOS_ARQUIVO.items():
        valor = str(bruto.get(chave) or "").strip()
        if not valor:
            bruto[chave] = padrao
            continue
        origem = Path(valor)
        if not origem.is_absolute():
            origem = config_antigo.parent / origem
        destino = DADOS_DIR / origem.name
        try:
            if origem.exists() and origem.resolve() != destino.resolve():
                if origem.is_dir():
                    shutil.copytree(origem, destino, dirs_exist_ok=True)
                else:
                    destino.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(origem, destino)
        except OSError:
            pass
        bruto[chave] = destino.name
    return bruto


def _preparar_dados() -> None:
    """Garante a pasta ConfGNRE com config, regras e schemas, migrando o layout antigo."""
    DADOS_DIR.mkdir(parents=True, exist_ok=True)
    if not CONFIG_PATH.exists():
        bruto = None
        for legado in (BASE_DIR / "config.json", RECURSOS / "config.json"):
            if legado.exists() and legado.resolve() != CONFIG_PATH:
                try:
                    bruto = _trazer_para_dados(
                        json.loads(legado.read_text(encoding="utf-8")), legado
                    )
                except (OSError, ValueError):
                    bruto = None
                break
        CONFIG_PATH.write_text(
            json.dumps(bruto or _config_inicial(), ensure_ascii=False, indent=4) + "\n",
            encoding="utf-8",
        )
    for nome in ("regras_uf.json", "schemas_gnre"):
        origem = RECURSOS / nome
        destino = DADOS_DIR / nome
        if destino.exists() or not origem.exists() or origem.resolve() == destino.resolve():
            continue
        try:
            if origem.is_dir():
                shutil.copytree(origem, destino)
            else:
                shutil.copy2(origem, destino)
        except OSError:
            pass


class _SemEstilo:
    """Evita que o ttkbootstrap sobrescreva as cores próprias dos widgets tk."""

    def __init__(self, *args, **kwargs):
        kwargs["autostyle"] = False
        super().__init__(*args, **kwargs)


class Quadro(_SemEstilo, tk.Frame):
    pass


class Rotulo(_SemEstilo, tk.Label):
    pass


class CaixaTexto(_SemEstilo, tk.Text):
    pass


class AreaDesenho(_SemEstilo, tk.Canvas):
    pass


class Janela(_SemEstilo, tk.Toplevel):
    pass


def _fonte_preferida(*nomes: str) -> str:
    disponiveis = set(tkfont.families())
    for nome in nomes:
        if nome in disponiveis:
            return nome
    return "TkDefaultFont"


def _tema_erp(estilo: "ttkb.Style") -> None:
    """Tema ttkbootstrap com a paleta do ERP (teal, branco e cinza)."""
    estilo.register_theme(
        ThemeDefinition(
            "erp",
            {
                "primary": ACENTO,
                "secondary": TEXTO_SUAVE,
                "success": SUCESSO,
                "info": ACENTO_CLARO,
                "warning": ALERTA,
                "danger": PERIGO,
                "light": "#F5F5F5",
                "dark": TEXTO,
                "bg": CARTAO,
                "fg": TEXTO,
                "selectbg": ACENTO,
                "selectfg": "#FFFFFF",
                "border": BORDA,
                "inputfg": TEXTO,
                "inputbg": CARTAO,
                "active": "#E1E1E1",
            },
        )
    )
    estilo.theme_use("erp")


class Acompanhamento:
    """Segue um recibo no portal até a guia sair; a interface é o PainelGuias."""

    _por_recibo: dict[str, "Acompanhamento"] = {}
    # O Chromium do robô usa um perfil único: só um robô do site por vez.
    _site_lock = threading.Lock()
    # Consultas ao recibo não rodam em paralelo (cliente SOAP não é thread-safe).
    _consulta_lock = threading.Lock()

    def __init__(self, app: "AppGNRE", resultado: ResultadoEmissao):
        self.app = app
        self.resultado = resultado
        self.recibo = resultado.numero_recibo or ""
        self.ambiente = resultado.ambiente
        self.ativo = True
        self.pronta = False
        self.falhou = False
        self.destino: Path | None = None
        # O prazo do robô do site (30 s) conta desde o clique em Emitir, não
        # desde a criação do painel: a emissão já gastou aguardar_segundos.
        self.inicio = float(
            getattr(resultado, "_inicio_emissao", 0) or time.monotonic()
        )
        self.fila: queue.Queue = queue.Queue()
        self.rotulo = self._rotulo_cte()
        self.status = "Lote recebido. Consultando o portal..."
        self._aviso_404 = False
        self._codigo_portal = "404"
        # Último código visto no portal; o robô em paralelo usa este estado.
        self._codigo_lote = ""
        # Momento da última resposta real do WS: o robô só assume quando o
        # WS para de responder (não apenas porque o lote está processando).
        self._ultima_resposta_ws = time.monotonic()
        self._site_liberado = False
        self._site_encerrado = False
        self._robot_cooldown = 0.0
        self._robot_rodando = False
        # Se a emissão já tentou o site antes de cair no painel, não repete.
        self._fallback_feito = bool(getattr(resultado, "_site_tentado", False))
        self._cliente = None
        self._cliente_cert_path = ""
        self._cliente_alt = None
        self._cliente_alt_path = ""
        self.uf = (
            resultado.dados.uf_favorecida if resultado.dados is not None else ""
        ) or ""
        self._uf_indisponivel = False
        self._proxima_checagem_uf = 0.0
        Acompanhamento._por_recibo[self.recibo] = self
        threading.Thread(target=self._trabalhar, daemon=True).start()
        # O robô do site começa JUNTO com o clique: preenche o formulário em
        # paralelo e só valida quando o lote falha ou não conclui em 45 s.
        if (
            self.ambiente == "1"
            and portal_guia is not None
            and self.app is not None
            and self.resultado.dados is not None
            and getattr(self.resultado.dados, "caminho", "")
            and not self._fallback_feito
        ):
            threading.Thread(target=self._robot_do_site, daemon=True).start()

    def encerrar(self) -> None:
        self.ativo = False
        if Acompanhamento._por_recibo.get(self.recibo) is self:
            Acompanhamento._por_recibo.pop(self.recibo, None)

    def tempo(self) -> str:
        decorrido = int(time.monotonic() - self.inicio)
        return f"{decorrido // 60:02d}:{decorrido % 60:02d}"

    def _rotulo_cte(self) -> str:
        if self.resultado.dados is not None:
            numero = numero_do_documento(self.resultado.dados.numero or "")
            if numero:
                return f"CT-e {numero}"
        if self.recibo:
            return f"recibo {self.recibo}"
        return "GNRE"

    def _uf_travada(self, config) -> bool:
        """True quando a UF está indisponível no GNRE (melhor só monitorar)."""
        if not self.uf:
            return False
        if time.monotonic() < self._proxima_checagem_uf:
            return self._uf_indisponivel
        self._proxima_checagem_uf = time.monotonic() + 120
        try:
            estado = disponibilidade_uf(
                self.uf, config=config, ambiente=self.ambiente
            )
        except Exception as erro:
            self.fila.put(
                ("aviso", f"Checagem da UF {self.uf} no portal falhou ({erro}).")
            )
            return self._uf_indisponivel
        if estado is None:
            if self._uf_indisponivel:
                self._uf_indisponivel = False
                self.fila.put(
                    (
                        "aviso",
                        f"UF {self.uf}: o portal não informou mais indisponibilidade; "
                        "retomando a consulta.",
                    )
                )
            return False
        comunicacao, requisicao = estado
        travada = comunicacao in {"I", "M"} or requisicao == "I"
        if travada:
            if not self._uf_indisponivel:
                self.fila.put(
                    (
                        "aviso",
                        f"UF {self.uf} indisponível no GNRE (comunicação "
                        f"{comunicacao or '?'}, requisição {requisicao or '?'}). "
                        "O app aguarda a UF voltar, sem reenviar o lote.",
                    )
                )
            self._uf_indisponivel = True
        else:
            if self._uf_indisponivel:
                self.fila.put(
                    (
                        "aviso",
                        f"A UF {self.uf} voltou a responder no GNRE; retomando a "
                        "consulta.",
                    )
                )
            self._uf_indisponivel = False
        return travada

    def _fallback_site(self, codigo: str) -> bool:
        """Emite pelo site nacional do GNRE quando o lote do WS não sai."""
        if self._fallback_feito or self.ambiente != "1":
            return False
        if time.monotonic() < self._robot_cooldown:
            return False
        if not Acompanhamento._site_lock.acquire(blocking=False):
            # Outro recibo já está no robô; tenta de novo no próximo ciclo.
            return False
        try:
            return self._fallback_site_agora(codigo)
        finally:
            Acompanhamento._site_lock.release()

    def _fallback_site_agora(self, codigo: str) -> bool:
        if self._fallback_feito or self.ambiente != "1":
            return False
        dados = self.resultado.dados
        caminho = getattr(dados, "caminho", "") if dados is not None else ""
        if not caminho or self.app is None:
            self.fila.put(
                (
                    "aviso",
                    "O site do GNRE não pôde ser acionado: falta o caminho do "
                    "XML do CT-e; sigo monitorando o lote.",
                )
            )
            return False
        self._fallback_feito = True
        resumo = self.resultado.resumo_lote or {}
        # Antes de emitir no site, confere o recibo de novo: se o lote do WS
        # concluiu nesse meio-tempo, a guia já existe e o site duplicaria.
        try:
            ultima = baixar_pdf_recibo(
                self.recibo,
                config=self.app.config,
                ambiente=self.ambiente,
                gerar_local=False,
                conferir=False,
                cliente=self._cliente_alt,
            )
        except Exception:
            ultima = None
        if ultima is not None and ultima.pdf_path:
            self._fallback_feito = False
            self.fila.put(
                (
                    "aviso",
                    "O lote concluiu enquanto o site era preparado; usando a "
                    "guia do portal, sem emitir de novo pelo site.",
                )
            )
            return False
        vencimento = resumo.get("data_vencimento") or (
            getattr(dados, "data_vencimento", None) if dados is not None else None
        )
        self.fila.put(
            (
                "aviso",
                f"Lote travado no portal ({codigo or 'sem retorno'}); emitindo "
                "pelo site do GNRE agora para entregar a guia o quanto antes.",
            )
        )
        try:
            site = self.app._emitir_pelo_site(
                caminho,
                dados,
                vencimento=vencimento,
                pagamento=resumo.get("data_pagamento"),
                tipo_doc_origem=resumo.get("documento_tipo"),
                detalhamento=resumo.get("detalhamento"),
                cancelar=self._robot_cancelado,
            )
        except Exception as erro:
            self.fila.put(
                (
                    "aviso",
                    f"O site do GNRE falhou ({erro}); sigo monitorando o lote.",
                )
            )
            return False
        if site is not None and site.sucesso and site.pdf_path:
            self._aceitar_site(site)
            return True
        detalhe = (
            " | ".join(site.mensagens) if site is not None else "robô indisponível"
        )
        self.fila.put(
            (
                "aviso",
                f"O site do GNRE não concluiu ({detalhe}); sigo monitorando o lote.",
            )
        )
        return False

    def _aceitar_site(self, site: ResultadoEmissao) -> None:
        """A guia do site substitui o lote pendente; o WS é abandonado."""
        recibo, guia_site = self.recibo, str(site.numero_controle or "")
        site.pdf_local = False
        site.numero_recibo = None
        self.resultado = site
        self.ativo = False
        self.encerrar()
        self.fila.put(("pdf", site.pdf_path))
        if recibo and guia_site and self.ambiente == "1" and self.app is not None:
            threading.Thread(
                target=self._vigiar_lote_abandonado,
                args=(recibo, guia_site),
                daemon=True,
            ).start()

    # O lote do WS não é cancelado quando o site emite: ele continua no portal
    # e pode concluir depois, gerando uma segunda guia para o mesmo CT-e.
    VIGIA_POR = 4 * 3600

    def _vigiar_lote_abandonado(self, recibo: str, guia_site: str) -> None:
        limite = time.monotonic() + self.VIGIA_POR
        while time.monotonic() < limite:
            time.sleep(60)
            try:
                achado = self._conferir_lote_abandonado(recibo, guia_site)
            except Exception:
                # 429, portal lento ou certificado: tenta no próximo ciclo.
                continue
            if achado is None:
                continue
            estado, detalhe = achado
            if estado == "duplicada":
                self.fila.put(("duplicada", (recibo, detalhe, guia_site)))
            elif detalhe:
                self.fila.put(
                    (
                        "aviso",
                        f"Lote do WS do {self.rotulo} encerrou sem guia "
                        f"({detalhe}); a guia do site segue valendo.",
                    )
                )
            return
        self.fila.put(
            (
                "aviso",
                f"Lote do WS do {self.rotulo} (recibo {recibo}) ainda estava em "
                "processamento após 4 h; se ele concluir depois, confira antes "
                "de pagar — pode gerar guia duplicada.",
            )
        )

    def _sessao_de_consulta(self, config, caminho_pfx: str, senha: str):
        certificado = carregar_certificado(caminho_pfx, senha)
        return ClienteGNRE(
            certificado,
            ambiente=self.ambiente,
            timeout=45,
            verificar_ssl=config.verificar_ssl,
        )

    def _consultar_abandonado(self, config, recibo: str) -> tuple[str, list[dict]]:
        with Acompanhamento._consulta_lock:
            with self._sessao_de_consulta(
                config, config.caminho_pfx, config.senha
            ) as cliente:
                consulta = cliente.consultar_lote(
                    recibo, incluir_pdf=False, timeout=40
                )
        situacao = consulta.get("situacao") or {}
        return str(situacao.get("codigo") or ""), list(consulta.get("guias") or [])

    def _consultar_com_outro_certificado(
        self, config, recibo: str
    ) -> tuple[str, list[dict]]:
        """603: o recibo pertence ao outro certificado guardado."""
        try:
            guardados = certificados_guardados(CONFIG_PATH)
        except Exception:
            return "603", []
        atual = str(config.caminho_pfx or "").lower()
        for item in guardados:
            caminho = str(item.get("pfx_path") or "")
            if not caminho or caminho.lower() == atual:
                continue
            try:
                with Acompanhamento._consulta_lock:
                    with self._sessao_de_consulta(
                        config,
                        caminho,
                        senha_guardada(CONFIG_PATH, item["indice"]),
                    ) as cliente:
                        consulta = cliente.consultar_lote(
                            recibo, incluir_pdf=False, timeout=40
                        )
            except Exception:
                continue
            situacao = consulta.get("situacao") or {}
            codigo = str(situacao.get("codigo") or "")
            if codigo != "603":
                return codigo, list(consulta.get("guias") or [])
        return "603", []

    def _conferir_lote_abandonado(
        self, recibo: str, guia_site: str
    ) -> tuple[str, list[str]] | tuple[str, str] | None:
        """Uma consulta do lote abandonado; None = seguir vigiando."""
        config = self.app.config
        if config is None:
            return ("fim", "")
        codigo, guias_no_ws = self._consultar_abandonado(config, recibo)
        if codigo == "603":
            codigo, guias_no_ws = self._consultar_com_outro_certificado(
                config, recibo
            )
        if codigo in {"402", "403"}:
            numeros = [str(guia.get("numero") or "") for guia in guias_no_ws]
            novas = [numero for numero in numeros if numero and numero != guia_site]
            if novas:
                return ("duplicada", novas)
            return ("fim", codigo)
        if codigo and codigo not in {"100", "400", "401"}:
            return ("fim", codigo)
        return None

    def _robot_do_site(self) -> None:
        """Robô do site iniciado no clique: emite se o lote não resolver."""
        if self.ambiente != "1" or self.app is None:
            return
        if not Acompanhamento._site_lock.acquire(blocking=False):
            # Outro robô está no portal; o painel assume pelo caminho normal.
            return
        self._fallback_feito = True
        self._robot_rodando = True
        try:
            dados = self.resultado.dados
            caminho = getattr(dados, "caminho", "") if dados is not None else ""
            if not caminho:
                self._fallback_feito = False
                return
            self.fila.put(
                (
                    "aviso",
                    "Robô do site do GNRE iniciado junto com o lote: preenchendo "
                    "o formulário em paralelo. Ele só emite se o lote falhar ou "
                    "não concluir em 45 s; aí assume a emissão pelo site.",
                )
            )
            resumo = self.resultado.resumo_lote or {}
            vencimento = resumo.get("data_vencimento") or (
                getattr(dados, "data_vencimento", None) if dados is not None else None
            )
            site = self.app._emitir_pelo_site(
                caminho,
                dados,
                vencimento=vencimento,
                pagamento=resumo.get("data_pagamento"),
                liberar=self._liberar_robot,
                tipo_doc_origem=resumo.get("documento_tipo"),
                detalhamento=resumo.get("detalhamento"),
                cancelar=self._robot_cancelado,
            )
            if site is not None and site.sucesso and site.pdf_path:
                self._aceitar_site(site)
            elif site is not None and not (
                self._site_encerrado and not self._site_liberado
            ):
                detalhe = " | ".join(site.mensagens) or "sem detalhe"
                self.fila.put(
                    (
                        "aviso",
                        f"O site do GNRE não concluiu ({detalhe}); "
                        "sigo monitorando o lote.",
                    )
                )
        except Exception as erro:
            self.fila.put(
                ("aviso", f"O robô do site falhou ({erro}); sigo monitorando o lote.")
            )
        finally:
            self._robot_rodando = False
            if not self._site_liberado and self.ativo and not self.resultado.pdf_path:
                # O robô terminou sem emitir e o lote segue pendente: permite
                # um novo robô depois da pausa (não repete o captcha em série).
                self._fallback_feito = False
                self._robot_cooldown = time.monotonic() + 180
            Acompanhamento._site_lock.release()

    def _robot_cancelado(self) -> bool:
        """True quando a guia do lote já saiu (ou o painel parou): robô encerra."""
        if self._site_encerrado or not self.ativo or self.resultado.pdf_path:
            self._site_encerrado = True
            return True
        return False

    def _liberar_robot(self):
        """Portão do robô paralelo: None espera, True emite, False descarta."""
        if self._site_liberado:
            return True
        if self._robot_cancelado():
            return False
        travado = self._codigo_lote in {"402", "403", "404"}
        # Lote sem concluir 45 s depois do clique (mesmo respondendo 400):
        # o site assume, para o usuário não ficar esperando o WS indefinidamente.
        preso = time.monotonic() - self.inicio >= 45
        if not (travado or preso):
            return None
        # Última conferência antes de emitir: o lote pode ter soltado a guia.
        ultima = None
        with Acompanhamento._consulta_lock:
            try:
                ultima = baixar_pdf_recibo(
                    self.recibo,
                    config=self.app.config,
                    ambiente=self.ambiente,
                    gerar_local=False,
                    conferir=False,
                    cliente=self._cliente_alt,
                )
            except Exception:
                ultima = None
        if ultima is not None and ultima.pdf_path:
            self.fila.put(
                (
                    "aviso",
                    "O lote concluiu enquanto o robô do site era preparado; usando "
                    "a guia do portal, sem emitir de novo pelo site.",
                )
            )
            self._site_encerrado = True
            return False
        self._site_liberado = True
        motivo = "falhou" if travado else "não concluiu em 45 s"
        self.fila.put(
            (
                "aviso",
                f"Lote {motivo} ({self._codigo_lote or 'sem retorno'}); "
                "concluindo a emissão pelo site do GNRE.",
            )
        )
        return True

    def _pdf_do_historico(self) -> Path | None:
        """PDF já registrado no histórico para este CT-e, se existir."""
        dados = self.resultado.dados
        chave = getattr(dados, "chave", "") if dados is not None else ""
        if not chave or self.app is None:
            return None
        item = self.app._item_do_indice(chave)
        pdf = item.get("pdf") if item is not None else None
        if pdf and Path(str(pdf)).exists():
            return Path(str(pdf))
        return None

    def _cliente_para(self, config):
        """Sessão mTLS reaproveitada nas consultas do painel."""
        if (
            self._cliente is not None
            and self._cliente_cert_path == str(config.caminho_pfx)
        ):
            return self._cliente
        self._fechar_cliente()
        try:
            certificado = carregar_certificado(config.caminho_pfx, config.senha)
            cliente = ClienteGNRE(
                certificado,
                ambiente=self.ambiente,
                timeout=config.timeout,
                verificar_ssl=config.verificar_ssl,
                log=lambda mensagem: self.fila.put(("log", mensagem)),
            ).__enter__()
        except Exception as erro:
            self.fila.put(
                (
                    "aviso",
                    f"Não foi possível reaproveitar a sessão segura ({erro}); "
                    "consultando com uma sessão nova.",
                )
            )
            self._cliente = None
            self._cliente_cert_path = ""
            return None
        self._cliente = cliente
        self._cliente_cert_path = str(config.caminho_pfx)
        return cliente

    def _fechar_cliente(self) -> None:
        cliente, self._cliente = self._cliente, None
        self._cliente_cert_path = ""
        alternativo, self._cliente_alt = self._cliente_alt, None
        self._cliente_alt_path = ""
        for sessao in (cliente, alternativo):
            if sessao is not None:
                sessao.__exit__(None, None, None)

    def _trocar_certificado_do_recibo(self, config, municipio):
        """603: consulta o recibo com os outros certificados, sem reenviar lote."""
        try:
            guardados = certificados_guardados(CONFIG_PATH)
        except Exception:
            return None
        atual = str(getattr(config, "caminho_pfx", "") or "").lower()
        for item in guardados:
            caminho = str(item.get("pfx_path") or "")
            if (
                not caminho
                or caminho.lower() == atual
                or caminho == self._cliente_alt_path
            ):
                continue
            try:
                certificado = carregar_certificado(
                    caminho, senha_guardada(CONFIG_PATH, item["indice"])
                )
                cliente = ClienteGNRE(
                    certificado,
                    ambiente=self.ambiente,
                    timeout=config.timeout,
                    verificar_ssl=config.verificar_ssl,
                    log=lambda mensagem: self.fila.put(("log", mensagem)),
                ).__enter__()
            except Exception as erro:
                self.fila.put(
                    (
                        "aviso",
                        f"Certificado {item.get('nome')} indisponível para "
                        f"consultar o recibo ({erro}).",
                    )
                )
                continue
            try:
                alternativa = baixar_pdf_recibo(
                    self.recibo,
                    config=config,
                    ambiente=self.ambiente,
                    municipio_nome=municipio,
                    gerar_local=True,
                    cliente=cliente,
                )
            except Exception:
                cliente.__exit__(None, None, None)
                continue
            codigo = str((alternativa.situacao or {}).get("codigo") or "")
            if codigo == "603":
                cliente.__exit__(None, None, None)
                continue
            self._cliente_alt = cliente
            self._cliente_alt_path = caminho
            self.fila.put(
                (
                    "aviso",
                    f"O recibo {self.recibo} pertence ao certificado "
                    f"{item.get('nome')}; consultando por ele, sem reenviar nada.",
                )
            )
            return alternativa
        return None

    def _trabalhar(self) -> None:
        try:
            self._acompanhar()
        finally:
            self._fechar_cliente()

    def _acompanhar(self) -> None:
        resumo = self.resultado.resumo_lote or {}
        esperado = {
            "valor_esperado": resumo.get("valor"),
            "uf_esperada": resumo.get("uf_favorecida")
            or (self.resultado.dados.uf_favorecida if self.resultado.dados else None),
            "cnpj_esperado": resumo.get("cnpj"),
            "chave_esperada": self.resultado.dados.chave if self.resultado.dados else None,
        }
        esperado = {chave: valor for chave, valor in esperado.items() if valor}
        if not self.uf:
            self.uf = str(esperado.get("uf_esperada") or "")
        municipio = (
            self.resultado.dados.emitente.municipio_nome
            if self.resultado.dados and self.resultado.dados.emitente
            else ""
        )
        limite = time.monotonic() + 4 * 3600
        # A primeira consulta é imediata: o painel assume a guia logo depois da
        # emissão e entrega o PDF sem esperar o ciclo de 60s.
        intervalo = 2
        if self.app.config is None:
            self.fila.put(
                ("erro", "Configuração indisponível; não consigo consultar o portal.")
            )
            return
        while self.ativo and time.monotonic() < limite:
            for _ in range(intervalo):
                if not self.ativo:
                    return
                time.sleep(1)
            if not self.ativo:
                return
            config = self.app.config
            if self._uf_indisponivel and self._uf_travada(config):
                self.fila.put(
                    (
                        "situacao",
                        (
                            "UF",
                            f"UF {self.uf} indisponível no GNRE — monitorando; "
                            "o lote será reenviado quando ela voltar",
                        ),
                    )
                )
                intervalo = 120
                continue
            try:
                with Acompanhamento._consulta_lock:
                    recuperacao = baixar_pdf_recibo(
                        self.recibo,
                        config=config,
                        ambiente=self.ambiente,
                        municipio_nome=municipio,
                        gerar_local=True,
                        cliente=self._cliente_alt or self._cliente_para(config),
                    )
            except Exception as erro:
                self.fila.put(
                    ("aviso", f"O portal não respondeu ({erro}); tentando de novo.")
                )
                # WS mudo (sem nenhuma resposta válida por 45 s): o site assume.
                if (
                    time.monotonic() - self._ultima_resposta_ws >= 45
                    and self._fallback_site("sem resposta")
                ):
                    return
                continue
            self._ultima_resposta_ws = time.monotonic()
            situacao = recuperacao.situacao or {}
            codigo = str(situacao.get("codigo") or "")
            if codigo == "603" and self._cliente_alt is None:
                alternativa = self._trocar_certificado_do_recibo(config, municipio)
                if alternativa is not None:
                    recuperacao = alternativa
                    situacao = recuperacao.situacao or {}
                    codigo = str(situacao.get("codigo") or "")
            self._codigo_lote = codigo
            descricao = situacao.get("descricao") or ""
            self.fila.put(("situacao", (codigo, descricao)))
            if recuperacao.pdf_path:
                divergencias = conferir_guias(
                    guias_pagaveis(recuperacao.guias), **esperado
                )
                if divergencias:
                    self.ativo = False
                    self.fila.put(
                        (
                            "erro",
                            "A guia do recibo "
                            + self.recibo
                            + " não confere com o CT-e; nenhum PDF foi entregue.\n- "
                            + "\n- ".join(divergencias),
                        )
                    )
                    return
                self.resultado.situacao = recuperacao.situacao
                self.resultado.guias = recuperacao.guias
                self.resultado.pdf_path = recuperacao.pdf_path
                self.ativo = False
                self.fila.put(("pdf", recuperacao.pdf_path))
                return
            if codigo == "402" and not guias_pagaveis(recuperacao.guias):
                if self._fallback_site(codigo):
                    return
                if self._robot_rodando:
                    # Robô do site já está emitindo por este recibo.
                    intervalo = 5
                    continue
                self.ativo = False
                self.fila.put(
                    (
                        "erro",
                        f"O portal concluiu o recibo {self.recibo} sem emitir guia "
                        f"({codigo}: {descricao}). Não há guia para pagar; confira "
                        "no portal e, se preciso, emita de novo.",
                    )
                )
                return
            if codigo in {"404", "403"} and not guias_pagaveis(recuperacao.guias):
                # 404 de CT-e que já tem guia no histórico: entrega o PDF na
                # hora (o portal deduplica o lote e nunca vai soltar esse recibo).
                if (
                    codigo == "404"
                    and self._pdf_do_historico() is not None
                    and self._fallback_site(codigo)
                ):
                    return
                # Erro de lote (404/403): o portal devolve o mesmo recibo a
                # cada reenvio e a guia não sai — o robô do site entra na hora
                # (decisão do usuário 2026-12-09: "quando der esses erros, pode
                # iniciar o robô"). O robô reconsulta o recibo antes de emitir.
                self._codigo_portal = codigo
                if not self._aviso_404:
                    self._aviso_404 = True
                    motivo = (
                        "o lote falhou no processamento"
                        if codigo == "404"
                        else "a guia foi invalidada no processamento"
                    )
                    self.fila.put(
                        (
                            "aviso",
                            f"O portal devolveu {codigo} para o recibo {self.recibo}: "
                            f"{motivo} e nenhuma guia foi gerada. É do portal, não do "
                            "certificado. Emitindo pelo site do GNRE agora.",
                        )
                    )
                if self._fallback_site(codigo):
                    return
                self.fila.put(
                    (
                        "situacao",
                        (
                            codigo,
                            "lote com erro no portal — aguardando liberação; "
                            "tentando recuperar",
                        ),
                    )
                )
                intervalo = 60
                continue
            # WS respondendo: o lote pode levar minutos (100/400/401); o robô
            # já emite pelo site se o lote não concluir em 45 s (acima).
            # Consulta frequente só para pegar a guia assim que sair.
            intervalo = 5 if codigo in {"100", "400", "401"} else 60
            if codigo == "603":
                # 603 é do certificado, não do lote: emitir pelo site aqui
                # poderia duplicar a guia de um lote que ainda está vivo.
                self.fila.put(
                    (
                        "aviso",
                        "O recibo pertence ao certificado que o criou e nenhum "
                        "certificado guardado conseguiu consultá-lo. Nada foi "
                        "reenviado; confira o certificado ativo.",
                    )
                )
        if self.ativo:
            self.ativo = False
            if self._uf_indisponivel:
                texto = (
                    f"A UF {self.uf} ficou indisponível no GNRE durante o "
                    f"acompanhamento e o recibo {self.recibo} não gerou guia. "
                    "Nada foi emitido; tente de novo quando a UF voltar a "
                    "responder no portal."
                )
            elif self._aviso_404:
                motivo = (
                    "erro de processamento"
                    if self._codigo_portal == "404"
                    else "guia invalidada no processamento"
                )
                texto = (
                    f"O portal manteve o recibo {self.recibo} com {motivo} "
                    f"({self._codigo_portal}) por 4 horas e nenhuma guia foi "
                    "gerada. Isso é do portal, não do certificado. Emita pelo site "
                    "do GNRE ou peça a liberação desse lote ao portal; confira "
                    "no portal antes de pagar qualquer guia."
                )
            else:
                texto = (
                    "O portal não concluiu em 4 horas. Emita o mesmo CT-e de novo "
                    "mais tarde para buscar a guia; nada foi reenviado."
                )
            self.fila.put(("erro", texto))


class PainelGuias(Quadro):
    """Campo fixo da tela principal com as guias ainda em acompanhamento."""

    COLUNAS = (
        ("guia", "Guia", 110, "w"),
        ("recibo", "Recibo", 112, "w"),
        ("situacao", "Situação", 520, "w"),
        ("tempo", "Tempo", 58, "center"),
    )

    def __init__(self, pai: tk.Widget, app: "AppGNRE"):
        super().__init__(pai, bg=CARTAO)
        self.app = app
        self.acompanhamentos: dict[str, Acompanhamento] = {}
        self._montar()
        self.after(300, self._processar)
        self.after(1000, self._relogio)

    def _montar(self) -> None:
        lista = Quadro(self, bg=CARTAO)
        lista.pack(fill="both", expand=True, pady=(0, 4))
        self.lista = ttk.Treeview(
            lista,
            columns=[coluna[0] for coluna in self.COLUNAS],
            show="headings",
            style="Chaves.Treeview",
            selectmode="browse",
            height=8,
        )
        for chave, titulo, largura, ancora in self.COLUNAS:
            self.lista.heading(chave, text=titulo)
            self.lista.column(chave, width=largura, anchor=ancora, stretch=False)
        barra = ttk.Scrollbar(lista, orient="vertical", command=self.lista.yview)
        self.lista.configure(yscrollcommand=barra.set)
        self.lista.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")
        self.lista.bind("<<TreeviewSelect>>", lambda _evento: self._detalhar())

        self.lbl_detalhe = ttk.Label(
            self, text="", style="Legenda.TLabel", wraplength=640, justify="left"
        )
        self.lbl_detalhe.pack(fill="x", pady=(2, 0))
        self.bind("<Configure>", self._ajustar_wrap)

        botoes = Quadro(self, bg=CARTAO)
        botoes.pack(fill="x", pady=(6, 2))
        ttkb.Button(
            botoes, text="Remover", bootstyle="secondary", command=self._remover
        ).pack(side="right")
        self.btn_pdf = ttk.Button(
            botoes,
            text="Abrir PDF",
            style="Acao.TButton",
            state="disabled",
            command=self._abrir,
        )
        self.btn_pdf.pack(side="right", padx=(0, 8))
        self.btn_parar = ttkb.Button(
            botoes,
            text="Parar",
            bootstyle="secondary-outline",
            command=self._parar,
        )
        self.btn_parar.pack(side="left")

    def _ajustar_wrap(self, evento) -> None:
        largura = max(evento.width - 24, 240)
        if largura != self.lbl_detalhe.cget("wraplength"):
            self.lbl_detalhe.configure(wraplength=largura)

    def adicionar(self, acompanhamento: Acompanhamento) -> None:
        self.acompanhamentos[acompanhamento.recibo] = acompanhamento
        self.lista.insert(
            "",
            "end",
            iid=acompanhamento.recibo,
            values=self._valores(acompanhamento),
        )
        self.selecionar(acompanhamento.recibo)
        self.app._painel_guias_atualizado()

    def selecionar(self, recibo: str) -> None:
        if self.lista.exists(recibo):
            self.lista.selection_set(recibo)
            self.lista.focus(recibo)
            self.lista.see(recibo)
            self._detalhar()

    def sem_guias(self) -> bool:
        return not self.acompanhamentos

    def _valores(self, acompanhamento: Acompanhamento) -> tuple:
        texto = " ".join(acompanhamento.status.split())
        if len(texto) > 110:
            texto = texto[:109] + "…"
        return (
            acompanhamento.rotulo,
            acompanhamento.recibo,
            texto,
            acompanhamento.tempo(),
        )

    def _atualizar_linha(self, acompanhamento: Acompanhamento) -> None:
        if self.lista.exists(acompanhamento.recibo):
            self.lista.item(
                acompanhamento.recibo, values=self._valores(acompanhamento)
            )

    def _selecionado(self) -> Acompanhamento | None:
        selecao = self.lista.selection()
        return self.acompanhamentos.get(selecao[0]) if selecao else None

    def _reapontar(self, acompanhamento: Acompanhamento, antigo: str, novo: str) -> None:
        self.acompanhamentos.pop(antigo, None)
        self.acompanhamentos[novo] = acompanhamento
        if Acompanhamento._por_recibo.get(antigo) is acompanhamento:
            Acompanhamento._por_recibo.pop(antigo, None)
        Acompanhamento._por_recibo[novo] = acompanhamento
        if self.lista.exists(antigo):
            self.lista.delete(antigo)
        if not self.lista.exists(novo):
            self.lista.insert(
                "", "end", iid=novo, values=self._valores(acompanhamento)
            )
        self.selecionar(novo)
        self.app._log(
            f"O portal aceitou um lote novo para o CT-e: recibo {novo} "
            f"(antes {antigo}); o acompanhamento segue por ele."
        )

    def _detalhar(self) -> None:
        acompanhamento = self._selecionado()
        if acompanhamento is None:
            self.lbl_detalhe.configure(text="", foreground=TEXTO_SUAVE)
            self.btn_pdf.configure(state="disabled")
            self.btn_parar.configure(state="disabled")
            return
        self.lbl_detalhe.configure(
            text=acompanhamento.status,
            foreground=PERIGO if acompanhamento.falhou else TEXTO_SUAVE,
        )
        self.btn_pdf.configure(
            state="normal" if acompanhamento.destino else "disabled"
        )
        self.btn_parar.configure(
            state="disabled"
            if (acompanhamento.pronta or acompanhamento.falhou or not acompanhamento.ativo)
            else "normal"
        )

    def _processar(self) -> None:
        if not self.winfo_exists():
            return
        for acompanhamento in list(self.acompanhamentos.values()):
            mudou = False
            try:
                while True:
                    tipo, dado = acompanhamento.fila.get_nowait()
                    if tipo == "aviso":
                        acompanhamento.status = dado
                        self.app._log(dado)
                    elif tipo == "situacao":
                        codigo, descricao = dado
                        if codigo == "UF":
                            texto = descricao
                        else:
                            texto = f"Portal: {codigo or 'processando'}"
                            if descricao:
                                texto += f" — {descricao}"
                        if texto != acompanhamento.status:
                            self.app._log(f"{acompanhamento.rotulo}: {texto}")
                        acompanhamento.status = texto
                    elif tipo == "pdf":
                        self._entregar(acompanhamento)
                    elif tipo == "novo_recibo":
                        self._reapontar(acompanhamento, *dado)
                    elif tipo == "duplicada":
                        recibo, novas, guia_site = dado
                        acompanhamento.status = (
                            "Guia duplicada no WS — NÃO PAGUE: " + ", ".join(novas)
                        )
                        self.app._log(
                            f"AVISO: o lote do WS (recibo {recibo}) concluiu depois "
                            f"da guia do site ({guia_site}) e criou a guia duplicada "
                            f"{', '.join(novas)} para o {acompanhamento.rotulo} — "
                            "NÃO PAGUE; peça o cancelamento na SEFAZ."
                        )
                        self.app._notificar_duplicada(
                            acompanhamento.rotulo, recibo, novas
                        )
                    elif tipo == "erro":
                        acompanhamento.status = dado
                        acompanhamento.falhou = True
                        acompanhamento.encerrar()
                        self.app._log(f"ERRO: {dado}")
                        self.bell()
                    mudou = True
            except queue.Empty:
                pass
            if mudou:
                self._atualizar_linha(acompanhamento)
                if self._selecionado() is acompanhamento:
                    self._detalhar()
                self.app._painel_guias_atualizado()
        self.after(300, self._processar)

    def _entregar(self, acompanhamento: Acompanhamento) -> None:
        acompanhamento.pronta = True
        acompanhamento.encerrar()
        destino = self.app._entregar_pdf(acompanhamento.resultado)
        if destino is None:
            acompanhamento.status = (
                "Guia baixada, mas não consegui salvar o PDF na pasta das guias."
            )
            acompanhamento.falhou = True
            self.app._log(
                "ERRO: a guia foi baixada, mas não consegui salvar o PDF na pasta "
                "das guias."
            )
            return
        acompanhamento.destino = destino
        acompanhamento.status = f"Guia pronta: {destino.name}"
        self.app.var_status.set(f"Guia pronta para pagamento: {destino.name}")
        if acompanhamento.resultado.pdf_local and acompanhamento.recibo:
            self.app._retomar_pdf(acompanhamento.resultado, silencioso=True)
        self.bell()
        self.app._painel_guias_atualizado()
        self.app._notificar_guia(acompanhamento)

    def _relogio(self) -> None:
        if not self.winfo_exists():
            return
        for acompanhamento in list(self.acompanhamentos.values()):
            if acompanhamento.ativo:
                self._atualizar_linha(acompanhamento)
        self.after(1000, self._relogio)

    def _abrir(self) -> None:
        acompanhamento = self._selecionado()
        if acompanhamento is not None and acompanhamento.destino is not None:
            self.app._abrir_pdf(acompanhamento.destino)

    def _parar(self) -> None:
        acompanhamento = self._selecionado()
        if acompanhamento is None or acompanhamento.pronta:
            return
        acompanhamento.encerrar()
        acompanhamento.status = (
            "A guia continua no portal. Emita o mesmo CT-e de novo para "
            "buscar o PDF quando o portal concluir."
        )
        acompanhamento.falhou = True
        self._atualizar_linha(acompanhamento)
        self._detalhar()

    def _remover(self) -> None:
        acompanhamento = self._selecionado()
        if acompanhamento is None:
            return
        if (
            acompanhamento.ativo
            and not acompanhamento.pronta
            and not messagebox.askyesno(
                "Remover guia",
                "Remover e parar de acompanhar esta guia?\n"
                "A guia continua no portal e pode ser buscada emitindo o mesmo "
                "CT-e de novo.",
                parent=self,
            )
        ):
            return
        acompanhamento.encerrar()
        self.acompanhamentos.pop(acompanhamento.recibo, None)
        if self.lista.exists(acompanhamento.recibo):
            self.lista.delete(acompanhamento.recibo)
        self._detalhar()
        self.app._painel_guias_atualizado()


def _data_do_historico(valor: str) -> str:
    try:
        return datetime.fromisoformat(str(valor)).strftime("%d/%m/%y %H:%M")
    except (TypeError, ValueError):
        return str(valor or "")


def _numero_do_historico(valor) -> float:
    texto = str(valor or "").strip().replace("R$", "").strip()
    if not texto:
        return 0.0
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def _formatar_moeda(numero: float) -> str:
    texto = f"{float(numero or 0):,.2f}"
    return f"R$ {texto}".replace(",", "X").replace(".", ",").replace("X", ".")


def _valor_do_historico(valor: str) -> str:
    texto = str(valor or "").strip()
    if not texto:
        return ""
    limpo = texto.replace("R$", "").strip()
    if "," in limpo:
        limpo = limpo.replace(".", "").replace(",", ".")
    try:
        return _formatar_moeda(float(limpo))
    except ValueError:
        return texto


def _pdf_na_pasta(pasta: Path, uf: str, cte: str) -> Path | None:
    if not cte:
        return None
    padroes = []
    if uf:
        padroes.append(f"Guia - {uf} - CTE {cte}*.pdf")
    padroes.append(f"Guia - * - CTE {cte}*.pdf")
    for padrao in padroes:
        achados = [item for item in pasta.glob(padrao) if item.is_file()]
        if achados:
            return max(achados, key=lambda item: item.stat().st_mtime)
    return None


def por_estado(linhas: list[dict]) -> dict[str, list[dict]]:
    grupos: dict[str, list[dict]] = {}
    for linha in linhas:
        grupos.setdefault(linha["uf"] or "—", []).append(linha)
    for guias in grupos.values():
        guias.sort(key=lambda linha: linha["data"])
    return dict(sorted(grupos.items()))


def exportar_relatorio_excel(destino: Path, rotulo: str, linhas: list[dict]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    borda = Border(*(4 * [Side(style="thin", color="D9D9D9")]))
    cabecalho = PatternFill("solid", fgColor="009999")
    cabecalho_fonte = Font(bold=True, color="FFFFFF")
    subtotal_fonte = Font(bold=True)
    moeda = 'R$ #,##0.00'
    grupos = por_estado(linhas)
    gerado_em = datetime.now().strftime("%d/%m/%Y às %H:%M")

    pasta = Workbook()
    resumo = pasta.active
    resumo.title = "Resumo por UF"
    resumo["A1"] = f"Relatório de guias · {rotulo}"
    resumo["A1"].font = Font(bold=True, size=13)
    resumo["A2"] = f"Gerado em {gerado_em}"
    resumo["A2"].font = Font(italic=True, size=9, color="555555")
    resumo.append([])
    resumo.append(["UF", "Guias", "Mercadoria", "Valor CT-e", "Valor guia"])
    for celula in resumo[resumo.max_row]:
        celula.fill = cabecalho
        celula.font = cabecalho_fonte
        celula.alignment = Alignment(horizontal="center")
        celula.border = borda
    for uf, guias in grupos.items():
        resumo.append(
            [
                uf,
                len(guias),
                round(sum(l.get("valor_mercadoria_num", 0) for l in guias), 2),
                round(sum(l.get("valor_cte_num", 0) for l in guias), 2),
                round(sum(l["valor_num"] for l in guias), 2),
            ]
        )
        for celula in resumo[resumo.max_row]:
            celula.border = borda
        for coluna in (3, 4, 5):
            resumo.cell(resumo.max_row, coluna).number_format = moeda
    resumo.append(
        [
            "Total geral",
            len(linhas),
            round(sum(l.get("valor_mercadoria_num", 0) for l in linhas), 2),
            round(sum(l.get("valor_cte_num", 0) for l in linhas), 2),
            round(sum(l["valor_num"] for l in linhas), 2),
        ]
    )
    for celula in resumo[resumo.max_row]:
        celula.font = subtotal_fonte
        celula.border = borda
    for coluna in (3, 4, 5):
        resumo.cell(resumo.max_row, coluna).number_format = moeda
    resumo.column_dimensions["A"].width = 16
    resumo.column_dimensions["B"].width = 10
    for letra in ("C", "D", "E"):
        resumo.column_dimensions[letra].width = 18

    guias_folha = pasta.create_sheet("Guias")
    guias_folha.append(
        ["Data", "UF", "CT-e", "Valor mercadoria", "Valor CT-e", "Valor guia"]
    )
    for celula in guias_folha[1]:
        celula.fill = cabecalho
        celula.font = cabecalho_fonte
        celula.alignment = Alignment(horizontal="center")
        celula.border = borda
    guias_folha.freeze_panes = "A2"
    for uf, guias in grupos.items():
        for linha in guias:
            guias_folha.append(
                [
                    _data_do_historico(linha["data"]),
                    linha["uf"],
                    linha["cte"],
                    round(linha.get("valor_mercadoria_num", 0), 2) or "",
                    round(linha.get("valor_cte_num", 0), 2) or "",
                    round(linha["valor_num"], 2),
                ]
            )
            for celula in guias_folha[guias_folha.max_row]:
                celula.border = borda
            for coluna in (4, 5, 6):
                guias_folha.cell(guias_folha.max_row, coluna).number_format = moeda
                guias_folha.cell(guias_folha.max_row, coluna).alignment = Alignment(
                    horizontal="right"
                )
        guias_folha.append(
            [
                f"Subtotal {uf} ({len(guias)} guia(s))",
                "",
                "",
                round(sum(l.get("valor_mercadoria_num", 0) for l in guias), 2) or "",
                round(sum(l.get("valor_cte_num", 0) for l in guias), 2) or "",
                round(sum(l["valor_num"] for l in guias), 2),
            ]
        )
        for celula in guias_folha[guias_folha.max_row]:
            celula.font = subtotal_fonte
            celula.border = borda
        for coluna in (4, 5, 6):
            guias_folha.cell(guias_folha.max_row, coluna).number_format = moeda
    guias_folha.append(
        [
            f"Total geral ({len(linhas)} guia(s))",
            "",
            "",
            round(sum(l.get("valor_mercadoria_num", 0) for l in linhas), 2) or "",
            round(sum(l.get("valor_cte_num", 0) for l in linhas), 2) or "",
            round(sum(l["valor_num"] for l in linhas), 2),
        ]
    )
    for celula in guias_folha[guias_folha.max_row]:
        celula.font = subtotal_fonte
        celula.border = borda
    for coluna in (4, 5, 6):
        guias_folha.cell(guias_folha.max_row, coluna).number_format = moeda
    guias_folha.append([])
    guias_folha.append([f"Relatório gerado em {gerado_em}"])
    guias_folha.cell(guias_folha.max_row, 1).font = Font(
        italic=True, size=9, color="555555"
    )
    for letra, largura in {"A": 26, "B": 6, "C": 10, "D": 18, "E": 16, "F": 14}.items():
        guias_folha.column_dimensions[letra].width = largura

    pasta.save(destino)


def exportar_relatorio_pdf(destino: Path, rotulo: str, linhas: list[dict]) -> None:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    estilos = getSampleStyleSheet()
    titulo = ParagraphStyle(
        "TituloRelatorio",
        parent=estilos["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=14,
        spaceAfter=2,
    )
    legenda = ParagraphStyle(
        "LegendaRelatorio",
        parent=estilos["Normal"],
        fontSize=9,
        textColor=colors.HexColor("#555555"),
    )
    estado = ParagraphStyle(
        "EstadoRelatorio",
        parent=estilos["Heading3"],
        fontName="Helvetica-Bold",
        fontSize=10.5,
        spaceBefore=10,
        spaceAfter=3,
    )
    grupos = por_estado(linhas)
    total_geral = sum(l["valor_num"] for l in linhas)

    documento = SimpleDocTemplate(
        str(destino),
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title=f"Relatório de guias {rotulo}",
    )
    base = TableStyle(
        [
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9D9D9")),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]
    )
    estilo_cabecalho = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#009999")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]
    elementos = [
        Paragraph("Relatório de guias", titulo),
        Paragraph(
            f"Período: {rotulo} · {len(linhas)} guia(s) · "
            f"Total geral {_formatar_moeda(total_geral)}",
            legenda,
        ),
        Paragraph(
            f"Gerado em {datetime.now().strftime('%d/%m/%Y às %H:%M')}",
            legenda,
        ),
        Spacer(1, 8),
        Paragraph("Resumo por estado", estado),
    ]
    resumo = [["UF", "Guias", "Mercadoria", "Vlr. CT-e", "Vlr. guia"]]
    for uf, guias in grupos.items():
        resumo.append(
            [
                uf,
                str(len(guias)),
                _formatar_moeda(sum(l.get("valor_mercadoria_num", 0) for l in guias)),
                _formatar_moeda(sum(l.get("valor_cte_num", 0) for l in guias)),
                _formatar_moeda(sum(l["valor_num"] for l in guias)),
            ]
        )
    resumo.append(
        [
            "Total geral",
            str(len(linhas)),
            _formatar_moeda(sum(l.get("valor_mercadoria_num", 0) for l in linhas)),
            _formatar_moeda(sum(l.get("valor_cte_num", 0) for l in linhas)),
            _formatar_moeda(total_geral),
        ]
    )
    tabela_resumo = Table(
        resumo, colWidths=[55, 45, 140, 130, 130], hAlign="LEFT"
    )
    tabela_resumo.setStyle(
        TableStyle(
            base.getCommands()
            + estilo_cabecalho
            + [
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F0F7F7")),
            ]
        )
    )
    elementos.append(tabela_resumo)

    for uf, guias in grupos.items():
        total_uf = sum(l["valor_num"] for l in guias)
        elementos.append(
            Paragraph(
                f"{uf} — {len(guias)} guia(s) · {_formatar_moeda(total_uf)}",
                estado,
            )
        )
        dados = [["Data", "UF", "CT-e", "Mercadoria", "Vlr. CT-e", "Vlr. guia"]]
        for linha in guias:
            mercadoria = linha.get("valor_mercadoria_num", 0)
            valor_cte = linha.get("valor_cte_num", 0)
            dados.append(
                [
                    _data_do_historico(linha["data"]),
                    linha["uf"],
                    linha["cte"],
                    _formatar_moeda(mercadoria) if mercadoria else "—",
                    _formatar_moeda(valor_cte) if valor_cte else "—",
                    _formatar_moeda(linha["valor_num"]),
                ]
            )
        dados.append(
            [
                "Subtotal",
                "",
                "",
                _formatar_moeda(
                    sum(l.get("valor_mercadoria_num", 0) for l in guias)
                ),
                _formatar_moeda(sum(l.get("valor_cte_num", 0) for l in guias)),
                _formatar_moeda(total_uf),
            ]
        )
        tabela = Table(
            dados, colWidths=[78, 32, 52, 110, 110, 110], hAlign="LEFT", repeatRows=1
        )
        tabela.setStyle(
            TableStyle(
                base.getCommands()
                + estilo_cabecalho
                + [
                    ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F0F7F7")),
                ]
            )
        )
        elementos.append(tabela)

    elementos.append(Spacer(1, 10))
    elementos.append(
        Paragraph(
            f"<b>Total geral: {_formatar_moeda(total_geral)}</b> · {len(linhas)} guia(s)",
            estilos["Normal"],
        )
    )
    documento.build(elementos)


def carregar_historico(
    config: ConfigGNRE | None, pasta_guias: Path
) -> list[dict]:
    """Guias emitidas pelo WS e pelos portais, da mais recente para a mais antiga."""
    pasta_guias = Path(pasta_guias)
    linhas: list[dict] = []

    def ler(caminho: Path | None):
        if caminho is None:
            return None
        try:
            return json.loads(Path(caminho).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None

    def pdf_do_item(uf: str, cte: str, registrado: str) -> str:
        if registrado and Path(registrado).is_file():
            return registrado
        achado = _pdf_na_pasta(pasta_guias, uf, cte)
        return str(achado) if achado else ""

    indice = ler(config.indice_guias) if config else None
    xmls_cte = relatorio_online.xmls_por_cte(DADOS_DIR)
    chaves_no_indice: set[tuple[str, str]] = set()
    if isinstance(indice, dict):
        for chave_indice, item in indice.items():
            if not isinstance(item, dict):
                continue
            if str(item.get("ambiente") or "1") != "1":
                continue
            chave = str(item.get("chave") or "")
            uf = str(item.get("uf") or "")
            cte = (
                numero_do_documento(chave) if chave else str(item.get("cte") or "")
            )
            if item.get("valor_mercadoria"):
                mercadoria = _numero_do_historico(item.get("valor_mercadoria"))
                valor_cte_num = _numero_do_historico(item.get("valor_cte"))
            else:
                mercadoria, valor_cte_num = relatorio_online.valores_do_xml(
                    xmls_cte.get(cte.zfill(9)) if cte else None
                )
            documento = (
                f"Recibo {item.get('recibo')}"
                if item.get("recibo")
                else str(item.get("numero_controle") or "")
            )
            linhas.append(
                {
                    "data": str(item.get("emitida_em") or ""),
                    "ambiente": {"1": "Produção", "2": "Homologação"}.get(
                        str(item.get("ambiente") or ""), "GNRE"
                    ),
                    "uf": uf,
                    "cte": cte,
                    "valor": _valor_do_historico(item.get("valor")),
                    "valor_num": _numero_do_historico(item.get("valor")),
                    "valor_mercadoria_num": mercadoria,
                    "valor_cte_num": valor_cte_num,
                    "documento": documento,
                    "pdf": pdf_do_item(uf, cte, str(item.get("pdf") or "")),
                    "origem_hist": "indice",
                    "chave_indice": chave_indice,
                }
            )
            chaves_no_indice.add((uf, cte))

    portal = ler(DADOS_DIR / "portal" / "emitidas.json")
    if isinstance(portal, list):
        for item in portal:
            if not isinstance(item, dict):
                continue
            uf = str(item.get("uf") or "")
            cte = str(item.get("cte") or "")
            if (uf, cte) in chaves_no_indice:
                continue
            identificador = str(item.get("identificador") or "")
            if len(identificador) > 34:
                identificador = identificador[:31] + "..."
            if item.get("valor_mercadoria"):
                mercadoria = _numero_do_historico(item.get("valor_mercadoria"))
                valor_cte_num = _numero_do_historico(item.get("valor_cte"))
            elif item.get("xml"):
                mercadoria, valor_cte_num = relatorio_online.valores_do_xml(
                    item.get("xml")
                )
            else:
                mercadoria, valor_cte_num = relatorio_online.valores_do_xml(
                    xmls_cte.get(cte.zfill(9)) if cte else None
                )
            linhas.append(
                {
                    "data": str(item.get("data_hora") or ""),
                    "ambiente": "Portal",
                    "uf": uf,
                    "cte": cte,
                    "valor": _valor_do_historico(item.get("valor")),
                    "valor_num": _numero_do_historico(item.get("valor")),
                    "valor_mercadoria_num": mercadoria,
                    "valor_cte_num": valor_cte_num,
                    "documento": identificador,
                    "pdf": pdf_do_item(uf, cte, str(item.get("pdf") or "")),
                    "origem_hist": "portal",
                    "portal_registro": {
                        "data_hora": str(item.get("data_hora") or ""),
                        "uf": uf,
                        "cte": cte,
                        "identificador": str(item.get("identificador") or ""),
                    },
                }
            )

    linhas.sort(key=lambda linha: linha["data"], reverse=True)
    return linhas


class JanelaHistorico(Janela):
    """Lista das guias emitidas, sem precisar abrir a pasta dos PDFs."""

    COLUNAS = (
        ("data", "Data", 108, "w"),
        ("ambiente", "Ambiente", 92, "center"),
        ("uf", "UF", 44, "center"),
        ("cte", "CT-e", 64, "center"),
        ("valor", "Valor", 96, "e"),
        ("documento", "Recibo / identificador", 220, "w"),
        ("pdf", "PDF", 52, "center"),
    )

    def __init__(self, master: tk.Tk, app: "AppGNRE"):
        super().__init__(master)
        self.app = app
        self._linhas: dict[str, dict] = {}
        self._todas: list[dict] = []
        self._filtradas: list[dict] = []
        self.var_mes = tk.StringVar()
        self.var_de = tk.StringVar()
        self.var_ate = tk.StringVar()
        self.title("Histórico de guias")
        self.configure(bg=CARTAO)
        self.minsize(940, 480)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self._montar()
        self._posicionar(master)
        self._carregar()

    def _montar(self) -> None:
        Quadro(self, bg=ACENTO, height=3).pack(fill="x", side="top")
        moldura = ttk.Frame(self, padding=(14, 12))
        moldura.pack(fill="both", expand=True)

        topo = ttk.Frame(moldura)
        topo.pack(fill="x")
        ttk.Label(topo, text="Histórico de guias", style="Secao.TLabel").pack(
            side="left"
        )
        self.lbl_resumo = ttk.Label(topo, text="", style="Legenda.TLabel")
        self.lbl_resumo.pack(side="right")

        filtros = ttk.Frame(moldura)
        filtros.pack(fill="x", pady=(10, 0))
        ttk.Label(filtros, text="Mês:", style="Legenda.TLabel").pack(side="left")
        self.combo_mes = ttk.Combobox(
            filtros,
            textvariable=self.var_mes,
            state="readonly",
            width=9,
            font=(self.app.fonte, 9),
        )
        self.combo_mes.pack(side="left", padx=(4, 14))
        self.combo_mes.bind(
            "<<ComboboxSelected>>", lambda _evento: self._escolher_mes()
        )
        ttk.Label(filtros, text="De:", style="Legenda.TLabel").pack(side="left")
        entrada_de = ttk.Entry(
            filtros, textvariable=self.var_de, width=11, style="Campo.TEntry"
        )
        entrada_de.pack(side="left", padx=(4, 10))
        ttk.Label(filtros, text="Até:", style="Legenda.TLabel").pack(side="left")
        entrada_ate = ttk.Entry(
            filtros, textvariable=self.var_ate, width=11, style="Campo.TEntry"
        )
        entrada_ate.pack(side="left", padx=(4, 6))
        ttk.Button(
            filtros, text="Aplicar", style="Acao.TButton", command=self._aplicar_filtro
        ).pack(side="left")
        ttk.Label(filtros, text="dd/mm/aaaa", style="Legenda.TLabel").pack(
            side="left", padx=(8, 0)
        )
        for entrada in (entrada_de, entrada_ate):
            entrada.bind("<Return>", lambda _evento: self._aplicar_filtro())

        conteudo = ttk.Frame(moldura)
        conteudo.pack(fill="both", expand=True, pady=(8, 10))
        lista = ttk.Frame(conteudo)
        lista.pack(side="left", fill="both", expand=True)
        self.lista = ttk.Treeview(
            lista,
            columns=[coluna[0] for coluna in self.COLUNAS],
            show="headings",
            style="Chaves.Treeview",
            selectmode="browse",
        )
        for chave, titulo, largura, ancora in self.COLUNAS:
            self.lista.heading(chave, text=titulo)
            self.lista.column(chave, width=largura, anchor=ancora, stretch=False)
        barra = ttk.Scrollbar(lista, orient="vertical", command=self.lista.yview)
        self.lista.configure(yscrollcommand=barra.set)
        self.lista.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")

        totais = ttk.Frame(conteudo)
        totais.pack(side="right", fill="y", padx=(10, 0))
        ttk.Label(totais, text="Totais por UF", style="Valor.TLabel").pack(
            anchor="w"
        )
        self.lista_totais = ttk.Treeview(
            totais,
            columns=("uf", "guias", "valor"),
            show="headings",
            style="Chaves.Treeview",
            height=9,
            selectmode="none",
        )
        self.lista_totais.heading("uf", text="UF")
        self.lista_totais.column("uf", width=44, anchor="center", stretch=False)
        self.lista_totais.heading("guias", text="Guias")
        self.lista_totais.column("guias", width=50, anchor="center", stretch=False)
        self.lista_totais.heading("valor", text="Valor")
        self.lista_totais.column("valor", width=118, anchor="e", stretch=False)
        self.lista_totais.pack(pady=(4, 4))
        self.lbl_total = ttk.Label(totais, text="", style="Valor.TLabel")
        self.lbl_total.pack(anchor="w")

        botoes = ttk.Frame(moldura)
        botoes.pack(fill="x")
        ttkb.Button(
            botoes, text="Fechar", bootstyle="secondary", command=self.destroy
        ).pack(side="right")
        ttk.Button(
            botoes, text="Abrir PDF", style="Acao.TButton", command=self._abrir
        ).pack(side="right", padx=(0, 8))
        ttkb.Button(
            botoes,
            text="Abrir pasta",
            bootstyle="secondary",
            command=self.app._abrir_pasta_guias,
        ).pack(side="left")
        ttkb.Button(
            botoes,
            text="Exportar",
            bootstyle="secondary",
            command=self._exportar,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            botoes,
            text="Atualizar",
            bootstyle="secondary",
            command=self._carregar,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            botoes,
            text="Incluir guia",
            bootstyle="secondary",
            command=self._incluir,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            botoes,
            text="Excluir guia",
            bootstyle="secondary",
            command=self._excluir,
        ).pack(side="left", padx=(8, 0))

        self.lista.bind("<Double-1>", lambda _evento: self._abrir())
        self.lista.bind("<Return>", lambda _evento: self._abrir())
        self.bind("<Escape>", lambda _evento: self.destroy())

    def _posicionar(self, master: tk.Tk) -> None:
        self.update_idletasks()
        largura = max(1000, self.winfo_reqwidth())
        altura = max(500, self.winfo_reqheight())
        x = master.winfo_rootx() + max(0, (master.winfo_width() - largura) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - altura) // 4)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

    @staticmethod
    def _mes_de(iso: str) -> str:
        try:
            return datetime.fromisoformat(str(iso or "")).strftime("%m/%Y")
        except ValueError:
            return ""

    @staticmethod
    def _no_periodo(iso: str, de: str, ate: str) -> bool:
        try:
            dia = datetime.fromisoformat(str(iso or "")).date().isoformat()
        except ValueError:
            return False
        if de and dia < de:
            return False
        if ate and dia > ate:
            return False
        return True

    @staticmethod
    def _data_entrada(texto: str) -> str:
        texto = (texto or "").strip()
        if not texto:
            return ""
        for formato in ("%d/%m/%Y", "%d/%m/%y"):
            try:
                return datetime.strptime(texto, formato).date().isoformat()
            except ValueError:
                continue
        raise ValueError(texto)

    def _carregar(self) -> None:
        self._todas = carregar_historico(self.app.config, self.app._pasta_guias())
        meses = sorted(
            {self._mes_de(linha["data"]) for linha in self._todas} - {""},
            reverse=True,
        )
        atual = datetime.now().strftime("%m/%Y")
        selecionado = self.var_mes.get()
        if selecionado not in meses:
            selecionado = atual if atual in meses else (meses[0] if meses else "")
        self.combo_mes.configure(values=meses)
        self.var_mes.set(selecionado)
        self._aplicar_filtro()

    def _escolher_mes(self) -> None:
        self.var_de.set("")
        self.var_ate.set("")
        self._aplicar_filtro()

    def _aplicar_filtro(self) -> None:
        try:
            de = self._data_entrada(self.var_de.get())
            ate = self._data_entrada(self.var_ate.get())
        except ValueError:
            messagebox.showwarning(
                "Data inválida",
                "Use o formato dd/mm/aaaa, por exemplo 01/12/2026.",
                parent=self,
            )
            return
        if de and ate and de > ate:
            messagebox.showwarning(
                "Período",
                "A data inicial é maior que a data final.",
                parent=self,
            )
            return
        if de or ate:
            linhas = [
                linha
                for linha in self._todas
                if self._no_periodo(linha["data"], de, ate)
            ]
            rotulo = f"{de or 'início'} a {ate or 'hoje'}"
        else:
            mes = self.var_mes.get()
            linhas = [
                linha
                for linha in self._todas
                if self._mes_de(linha["data"]) == mes
            ]
            rotulo = mes or "todas"
        self._filtradas = linhas
        self._preencher(linhas)
        total = sum(linha["valor_num"] for linha in linhas)
        self.lbl_resumo.configure(
            text=f"{len(linhas)} guia(s) · {rotulo}"
        )
        self.lbl_total.configure(text=f"Total: {_formatar_moeda(total)}")

    def _preencher(self, linhas: list[dict]) -> None:
        for iid in self.lista.get_children():
            self.lista.delete(iid)
        self._linhas = {}
        for posicao, linha in enumerate(linhas, start=1):
            iid = f"linha{posicao}"
            self._linhas[iid] = linha
            self.lista.insert(
                "",
                "end",
                iid=iid,
                values=(
                    _data_do_historico(linha["data"]),
                    linha["ambiente"],
                    linha["uf"],
                    linha["cte"],
                    linha["valor"],
                    linha["documento"],
                    "Sim" if linha["pdf"] else "—",
                ),
            )
        self._totais(linhas)

    def _totais(self, linhas: list[dict]) -> None:
        for iid in self.lista_totais.get_children():
            self.lista_totais.delete(iid)
        por_uf: dict[str, list[float]] = {}
        for linha in linhas:
            registro = por_uf.setdefault(linha["uf"] or "—", [0, 0.0])
            registro[0] += 1
            registro[1] += linha["valor_num"]
        for uf in sorted(por_uf):
            quantidade, valor = por_uf[uf]
            self.lista_totais.insert(
                "", "end", values=(uf, int(quantidade), _formatar_moeda(valor))
            )

    @staticmethod
    def _por_estado(linhas: list[dict]) -> dict[str, list[dict]]:
        return por_estado(linhas)

    def _exportar(self) -> None:
        linhas = self._filtradas
        if not linhas:
            messagebox.showinfo(
                "Relatório", "Não há guias no filtro atual.", parent=self
            )
            return
        if self.var_de.get().strip() or self.var_ate.get().strip():
            rotulo = f"{self.var_de.get().strip() or 'inicio'} a {self.var_ate.get().strip() or 'hoje'}"
        else:
            rotulo = self.var_mes.get() or "todas"
        nome = f"Relatorio guias {rotulo.replace('/', '-')}"
        destino = filedialog.asksaveasfilename(
            parent=self,
            title="Salvar relatório de guias",
            initialdir=str(self.app._pasta_guias()),
            initialfile=f"{nome}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel", "*.xlsx"), ("Relatório PDF", "*.pdf")],
        )
        if not destino:
            return
        try:
            if destino.lower().endswith(".pdf"):
                self._exportar_pdf(Path(destino), rotulo, linhas)
            else:
                self._exportar_excel(Path(destino), rotulo, linhas)
        except (OSError, ImportError, ValueError) as erro:
            messagebox.showerror(
                "Relatório", f"Não foi possível salvar o relatório: {erro}", parent=self
            )
            return
        self.app._log(f"Relatório do histórico salvo: {destino}")
        messagebox.showinfo(
            "Relatório", f"Relatório salvo em:\n{destino}", parent=self
        )

    def _exportar_excel(self, destino: Path, rotulo: str, linhas: list[dict]) -> None:
        exportar_relatorio_excel(destino, rotulo, linhas)

    def _exportar_pdf(self, destino: Path, rotulo: str, linhas: list[dict]) -> None:
        exportar_relatorio_pdf(destino, rotulo, linhas)

    def _selecionada(self) -> dict | None:
        selecao = self.lista.selection()
        return self._linhas.get(selecao[0]) if selecao else None

    def _excluir(self) -> None:
        linha = self._selecionada()
        if linha is None:
            messagebox.showinfo(
                "Histórico", "Selecione uma guia na lista.", parent=self
            )
            return
        descricao = (
            f"{linha['uf'] or 'UF ?'} · CT-e {linha['cte'] or '?'} · "
            f"{linha['valor'] or 'sem valor'}"
        )
        if not messagebox.askyesno(
            "Excluir guia",
            "Excluir esta guia do histórico e dos relatórios?\n\n"
            f"{descricao}\n\n"
            "A guia continua valendo no portal; a exclusão só apaga o registro "
            "aqui. O CT-e deixa de ficar protegido contra uma nova emissão.",
            parent=self,
        ):
            return
        try:
            if linha.get("origem_hist") == "portal":
                removida = self._excluir_do_portal(
                    dict(linha.get("portal_registro") or {})
                )
            else:
                removida = self._excluir_do_indice(
                    str(linha.get("chave_indice") or "")
                )
        except (OSError, ValueError, ErroIndiceCorrompido) as erro:
            messagebox.showerror(
                "Excluir guia",
                f"Não foi possível excluir o registro: {erro}",
                parent=self,
            )
            return
        if not removida:
            messagebox.showwarning(
                "Excluir guia",
                "O registro não foi encontrado no arquivo; atualize a lista.",
                parent=self,
            )
            return
        self.app._log(f"Histórico: guia {descricao} excluída.")
        self._carregar()

    def _excluir_do_indice(self, chave_indice: str) -> bool:
        if not chave_indice or self.app.config is None:
            return False
        estado = {"removida": False}

        def remover(indice: dict) -> bool:
            if chave_indice not in indice:
                return False
            indice.pop(chave_indice, None)
            estado["removida"] = True
            return True

        atualizar_indice_guias(self.app.config, remover, tolerante=True)
        return estado["removida"]

    @staticmethod
    def _excluir_do_portal(alvo: dict) -> bool:
        caminho = DADOS_DIR / "portal" / "emitidas.json"
        if not caminho.exists():
            return False
        try:
            dados = json.loads(caminho.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return False
        if not isinstance(dados, list):
            return False

        def bate(item) -> bool:
            if not isinstance(item, dict):
                return False
            return (
                str(item.get("data_hora") or "") == alvo.get("data_hora", "")
                and str(item.get("uf") or "") == alvo.get("uf", "")
                and str(item.get("cte") or "") == alvo.get("cte", "")
                and (
                    not alvo.get("identificador")
                    or str(item.get("identificador") or "")
                    == alvo.get("identificador")
                )
            )

        restantes = [item for item in dados if not bate(item)]
        if len(restantes) == len(dados):
            return False
        backup = caminho.with_name(caminho.name + ".bak")
        try:
            backup.write_text(
                json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError:
            pass
        caminho.write_text(
            json.dumps(restantes, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        return True

    def _incluir(self) -> None:
        janela = tk.Toplevel(self)
        janela.title("Incluir guia no histórico")
        janela.configure(bg=CARTAO)
        janela.transient(self)
        janela.resizable(False, False)
        Quadro(janela, bg=ACENTO, height=3).pack(fill="x", side="top")
        corpo = ttk.Frame(janela, padding=(16, 12))
        corpo.pack(fill="both", expand=True)

        variaveis: dict[str, tk.StringVar] = {}

        def campo(nome: str) -> tk.StringVar:
            variavel = tk.StringVar()
            variaveis[nome] = variavel
            return variavel

        definicao = (
            ("UF favorecida", "uf", 6),
            ("CT-e", "cte", 12),
            ("Chave do CT-e (44 dígitos, opcional)", "chave", 48),
            ("Valor da guia (R$)", "valor", 14),
            ("Recibo (opcional)", "recibo", 18),
            ("Nº de controle (opcional)", "controle", 18),
            ("Linha digitável (opcional)", "linha", 48),
            ("Vencimento dd/mm/aaaa (opcional)", "vencimento", 12),
        )
        for posicao, (rotulo, nome, largura) in enumerate(definicao):
            ttk.Label(corpo, text=rotulo, style="Legenda.TLabel").grid(
                row=posicao, column=0, sticky="w", pady=3
            )
            ttk.Entry(
                corpo,
                textvariable=campo(nome),
                width=largura,
                style="Campo.TEntry",
            ).grid(row=posicao, column=1, sticky="w", padx=(8, 0), pady=3)

        linha_pdf = len(definicao)
        ttk.Label(corpo, text="PDF da guia (opcional)", style="Legenda.TLabel").grid(
            row=linha_pdf, column=0, sticky="w", pady=3
        )
        caixa_pdf = ttk.Frame(corpo)
        caixa_pdf.grid(row=linha_pdf, column=1, sticky="w", padx=(8, 0), pady=3)
        ttk.Entry(
            caixa_pdf,
            textvariable=campo("pdf"),
            width=44,
            style="Campo.TEntry",
        ).pack(side="left")

        def procurar_pdf() -> None:
            escolhido = filedialog.askopenfilename(
                parent=janela,
                title="PDF da guia",
                initialdir=str(self.app._pasta_guias()),
                filetypes=[("PDF", "*.pdf")],
            )
            if escolhido:
                variaveis["pdf"].set(escolhido)

        ttk.Button(
            caixa_pdf, text="Procurar", style="Acao.TButton", command=procurar_pdf
        ).pack(side="left", padx=(6, 0))

        def salvar() -> None:
            uf = variaveis["uf"].get().strip().upper()
            cte = somente_digitos(variaveis["cte"].get())
            chave = somente_digitos(variaveis["chave"].get())
            valor = _numero_do_historico(variaveis["valor"].get())
            try:
                vencimento = self._data_entrada(variaveis["vencimento"].get())
            except ValueError:
                messagebox.showwarning(
                    "Incluir guia",
                    "Vencimento inválido; use dd/mm/aaaa (ou deixe em branco).",
                    parent=janela,
                )
                return
            if len(uf) != 2 or not uf.isalpha():
                messagebox.showwarning(
                    "Incluir guia", "Informe a UF com duas letras.", parent=janela
                )
                return
            if not cte:
                messagebox.showwarning(
                    "Incluir guia", "Informe o número do CT-e.", parent=janela
                )
                return
            if valor <= 0:
                messagebox.showwarning(
                    "Incluir guia", "Informe o valor da guia.", parent=janela
                )
                return
            if chave and len(chave) != 44:
                messagebox.showwarning(
                    "Incluir guia",
                    "A chave do CT-e precisa ter 44 dígitos.",
                    parent=janela,
                )
                return
            item = {
                "chave": chave,
                "ambiente": "1",
                "uf": uf,
                "cte": cte,
                "valor": f"{valor:.2f}",
                "recibo": somente_digitos(variaveis["recibo"].get()),
                "numero_controle": somente_digitos(variaveis["controle"].get()),
                "linha_digitavel": somente_digitos(variaveis["linha"].get()),
                "data_vencimento": vencimento,
                "pdf": variaveis["pdf"].get().strip(),
                "manual": True,
                "origem": "manual",
                "emitida_em": datetime.now().isoformat(timespec="seconds"),
            }
            item = {campo_nome: valor_item for campo_nome, valor_item in item.items() if valor_item}
            chave_indice = (
                f"1:{chave}"
                if chave
                else f"1:manual-{datetime.now().strftime('%Y%m%d%H%M%S')}-{cte}"
            )
            estado = {"existia": False}

            def adicionar(indice: dict) -> bool:
                if chave and f"1:{chave}" in indice:
                    estado["existia"] = True
                    return False
                indice[chave_indice] = item
                return True

            try:
                atualizar_indice_guias(self.app.config, adicionar, tolerante=True)
            except (OSError, ValueError, ErroIndiceCorrompido) as erro:
                messagebox.showerror(
                    "Incluir guia",
                    f"Não foi possível gravar a guia: {erro}",
                    parent=janela,
                )
                return
            if estado["existia"]:
                messagebox.showwarning(
                    "Incluir guia",
                    "Já existe uma guia registrada para esta chave de CT-e.",
                    parent=janela,
                )
                return
            self.app._log(
                f"Histórico: guia {uf} CT-e {cte} "
                f"({_formatar_moeda(valor)}) incluída manualmente."
            )
            janela.destroy()
            self._carregar()

        rodape = ttk.Frame(corpo)
        rodape.grid(row=linha_pdf + 1, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttkb.Button(
            rodape, text="Cancelar", bootstyle="secondary", command=janela.destroy
        ).pack(side="right")
        ttk.Button(
            rodape, text="Salvar", style="Acao.TButton", command=salvar
        ).pack(side="right", padx=(0, 8))
        janela.bind("<Escape>", lambda _evento: janela.destroy())
        janela.bind("<Return>", lambda _evento: salvar())
        janela.update_idletasks()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - janela.winfo_width()) // 2)
        y = self.winfo_rooty() + 80
        janela.geometry(f"+{x}+{y}")
        janela.grab_set()

    def _abrir(self) -> None:
        linha = self._selecionada()
        if linha is None:
            messagebox.showinfo(
                "Histórico", "Selecione uma guia na lista.", parent=self
            )
            return
        if linha["pdf"] and Path(linha["pdf"]).is_file():
            self.app._abrir_pdf(Path(linha["pdf"]))
            return
        messagebox.showwarning(
            "PDF não encontrado",
            "O PDF desta guia não está mais na pasta das guias.\n"
            "Use 'Abrir pasta' para conferir se o arquivo foi movido.",
            parent=self,
        )


SENHA_ADMIN_ONLINE = (
    "df0d6ff73b93d2fafeb576c0b49fdf4ecf29d833d4446b571b60985615b1a728"
)
SAL_SENHA_ONLINE = "gnre-relatorio-online-2026"


def _senha_admin_ok(texto: str) -> bool:
    import hashlib

    return (
        hashlib.sha256((SAL_SENHA_ONLINE + texto).encode("utf-8")).hexdigest()
        == SENHA_ADMIN_ONLINE
    )


class JanelaRelatorioOnline(Janela):
    """Envio para a planilha do Drive e relatório mensal de todos os PCs."""

    def __init__(self, master: tk.Tk, app: "AppGNRE"):
        super().__init__(master)
        self.app = app
        self.dados = relatorio_online.carregar(DADOS_DIR)
        self._ocupado = False
        self.title("Relatório mensal (online)")
        self.configure(bg=CARTAO)
        self.resizable(False, False)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.var_url = tk.StringVar(value=self.dados["url"])
        self.var_token = tk.StringVar(value=self.dados["token"])
        self.var_computador = tk.StringVar(value=self.dados["computador"])
        self.var_ativo = tk.BooleanVar(value=bool(self.dados["ativo"]))
        self.var_mes = tk.StringVar(value=self._meses()[-1])
        self._campos_liberados = False
        self._montar()
        self._posicionar(master)
        self._atualizar_status()

    @staticmethod
    def _meses(quantidade: int = 24) -> list[str]:
        hoje = date.today()
        meses: list[str] = []
        ano, mes = hoje.year, hoje.month
        for _ in range(quantidade):
            meses.append(f"{mes:02d}/{ano}")
            mes -= 1
            if mes == 0:
                mes = 12
                ano -= 1
        return list(reversed(meses))

    def _posicionar(self, master: tk.Tk) -> None:
        self.update_idletasks()
        largura = self.winfo_reqwidth()
        altura = self.winfo_reqheight()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - largura) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - altura) // 4)
        self.geometry(f"+{x}+{y}")

    def _montar(self) -> None:
        Quadro(self, bg=ACENTO, height=3).pack(fill="x", side="top")
        moldura = ttk.Frame(self, padding=(16, 12))
        moldura.pack(fill="both", expand=True)
        ttk.Label(
            moldura, text="Relatório mensal (online)", style="Secao.TLabel"
        ).pack(anchor="w")
        ttk.Label(
            moldura,
            text=(
                "Envia só data, UF, CT-e, valor da guia, valor da mercadoria, "
                "valor do CT-e e o nome deste computador para a sua planilha no "
                "Drive (aba de cada mês). O relatório local continua igual."
            ),
            style="Legenda.TLabel",
            wraplength=520,
            justify="left",
        ).pack(anchor="w", pady=(4, 10))

        campos = ttk.Frame(moldura)
        campos.pack(fill="x")
        ttk.Label(campos, text="URL do Web App:", style="Legenda.TLabel").grid(
            row=0, column=0, sticky="e", padx=(0, 6), pady=3
        )
        self.entrada_url = ttk.Entry(
            campos, textvariable=self.var_url, width=58, state="readonly"
        )
        self.entrada_url.grid(row=0, column=1, sticky="we", pady=3)
        ttk.Label(campos, text="Token:", style="Legenda.TLabel").grid(
            row=1, column=0, sticky="e", padx=(0, 6), pady=3
        )
        self.entrada_token = ttk.Entry(
            campos, textvariable=self.var_token, width=34, state="readonly"
        )
        self.entrada_token.grid(row=1, column=1, sticky="w", pady=3)
        self.btn_desbloquear = ttk.Button(
            campos, text="Desbloquear", command=self._desbloquear
        )
        self.btn_desbloquear.grid(row=1, column=2, sticky="w", padx=(8, 0), pady=3)
        ttk.Label(campos, text="Computador:", style="Legenda.TLabel").grid(
            row=2, column=0, sticky="e", padx=(0, 6), pady=3
        )
        ttk.Entry(campos, textvariable=self.var_computador, width=30).grid(
            row=2, column=1, sticky="w", pady=3
        )
        ttk.Checkbutton(
            campos,
            text="Enviar as guias automaticamente",
            variable=self.var_ativo,
        ).grid(row=3, column=1, sticky="w", pady=(3, 0))
        campos.columnconfigure(1, weight=1)

        acoes = ttk.Frame(moldura)
        acoes.pack(fill="x", pady=(10, 0))
        ttk.Button(
            acoes,
            text="Salvar e testar",
            style="Acao.TButton",
            command=self._salvar,
        ).pack(side="left")
        ttk.Button(
            acoes,
            text="Enviar pendentes agora",
            command=self._enviar_pendentes,
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            acoes, text="Abrir planilha", command=self._abrir_planilha
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            acoes, text="Exportar configuração", command=self._exportar_config
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            acoes, text="Importar configuração", command=self._importar_config
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            acoes, text="Como configurar", command=self._instrucoes
        ).pack(side="left", padx=(8, 0))

        Quadro(moldura, bg=BORDA, height=1).pack(fill="x", pady=(12, 10))
        baixar = ttk.Frame(moldura)
        baixar.pack(fill="x")
        ttk.Label(baixar, text="Mês:", style="Legenda.TLabel").pack(side="left")
        ttk.Combobox(
            baixar,
            textvariable=self.var_mes,
            values=self._meses(),
            state="readonly",
            width=9,
            font=(self.app.fonte, 9),
        ).pack(side="left", padx=(4, 12))
        self.btn_baixar = ttk.Button(
            baixar,
            text="Baixar relatório mensal",
            style="Acao.TButton",
            command=self._baixar,
        )
        self.btn_baixar.pack(side="right")

        self.lbl_status = ttk.Label(
            moldura, text="", style="Legenda.TLabel", wraplength=560, justify="left"
        )
        self.lbl_status.pack(anchor="w", pady=(10, 0))
        ttk.Button(moldura, text="Fechar", command=self.destroy).pack(
            anchor="e", pady=(10, 0)
        )

    def _desbloquear(self) -> None:
        if self._campos_liberados:
            return
        senha = self._pedir_senha_admin()
        if senha is None:
            return
        if not _senha_admin_ok(senha):
            self._dizer("Senha incorreta; os campos continuam bloqueados.", erro=True)
            return
        self._campos_liberados = True
        self.entrada_url.configure(state="normal")
        self.entrada_token.configure(state="normal")
        self.btn_desbloquear.configure(text="Liberado", state="disabled")
        self._dizer("Campos liberados para edição nesta janela.")

    def _pedir_senha_admin(self) -> str | None:
        janela = tk.Toplevel(self)
        janela.title("Senha de administrador")
        janela.configure(bg=CARTAO)
        janela.resizable(False, False)
        janela.transient(self)
        moldura = ttk.Frame(janela, padding=(16, 12))
        moldura.pack(fill="both", expand=True)
        ttk.Label(
            moldura,
            text="A URL e o token só mudam com a senha de administrador.",
            style="Legenda.TLabel",
            wraplength=280,
            justify="left",
        ).pack(anchor="w", pady=(0, 8))
        var = tk.StringVar()
        entrada = ttk.Entry(moldura, textvariable=var, show="*", width=34)
        entrada.pack(fill="x")
        resultado = {"senha": None}

        def confirmar(_evento=None):
            resultado["senha"] = var.get()
            janela.destroy()

        def cancelar(_evento=None):
            janela.destroy()

        botoes = ttk.Frame(moldura)
        botoes.pack(fill="x", pady=(10, 0))
        ttk.Button(
            botoes, text="Desbloquear", style="Acao.TButton", command=confirmar
        ).pack(side="right")
        ttk.Button(botoes, text="Cancelar", command=cancelar).pack(
            side="right", padx=(0, 8)
        )
        janela.bind("<Return>", confirmar)
        janela.bind("<Escape>", cancelar)
        janela.update_idletasks()
        largura = janela.winfo_reqwidth()
        altura = janela.winfo_reqheight()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - largura) // 2)
        y = self.winfo_rooty() + max(0, (self.winfo_height() - altura) // 3)
        janela.geometry(f"+{x}+{y}")
        entrada.focus_set()
        janela.grab_set()
        janela.wait_window()
        return resultado["senha"]

    def _atualizar_status(self) -> None:
        dados = self.dados
        if relatorio_online.configurado(dados):
            texto = f"Ativo · computador {dados['computador']}"
            if dados.get("ultimo_envio"):
                texto += f" · último envio {dados['ultimo_envio'][:16].replace('T', ' ')}"
            texto += f" · {len(dados.get('enviados') or [])} guia(s) já enviadas."
        elif dados.get("ativo"):
            texto = "Ativo, mas falta URL ou token."
        else:
            texto = "Desligado. O relatório local continua funcionando normalmente."
        self.lbl_status.configure(text=texto)

    def _dizer(self, texto: str, erro: bool = False) -> None:
        self.lbl_status.configure(text=texto, foreground=PERIGO if erro else "")

    def _ler_campos(self, avisar: bool = True) -> bool:
        url = self.var_url.get().strip()
        token = self.var_token.get().strip()
        computador = self.var_computador.get().strip()
        ativo = bool(self.var_ativo.get())
        if ativo or url or token:
            if not url.lower().startswith(("https://", "http://")):
                if avisar:
                    messagebox.showwarning(
                        "Relatório online",
                        "Cole a URL do Web App (termina em /exec).",
                        parent=self,
                    )
                return False
            if len(token) < 6:
                if avisar:
                    messagebox.showwarning(
                        "Relatório online",
                        "O token deve ser o mesmo configurado no Apps Script "
                        "(mínimo 6 caracteres).",
                        parent=self,
                    )
                return False
            if not computador:
                if avisar:
                    messagebox.showwarning(
                        "Relatório online",
                        "Informe um nome para este computador (ex.: Escritorio).",
                        parent=self,
                    )
                return False
        self.dados.update(
            {"url": url, "token": token, "computador": computador, "ativo": ativo}
        )
        try:
            relatorio_online.salvar(DADOS_DIR, self.dados)
        except relatorio_online.ErroOnline as erro:
            if avisar:
                messagebox.showerror("Relatório online", str(erro), parent=self)
            return False
        return True

    def _salvar(self) -> None:
        if not self._ler_campos():
            return
        if not relatorio_online.configurado(self.dados):
            self._atualizar_status()
            self._dizer("Configuração salva. O envio está desligado.")
            return
        self._dizer("Testando a conexão com a planilha...")
        self._executar(self._testar_conexao, self._depois_testar)

    def _testar_conexao(self) -> str:
        return relatorio_online.testar_conexao(DADOS_DIR)

    def _depois_testar(self, planilha: str, erro: str) -> None:
        self.dados = relatorio_online.carregar(DADOS_DIR)
        self._atualizar_status()
        if erro:
            self._dizer(f"Configuração salva, mas o teste falhou: {erro}", erro=True)
            return
        self._dizer("Conectado. Planilha pronta no seu Drive.")
        self._enviar_pendentes(silencioso=True, diario=True)
        if planilha:
            self.app._log(f"Relatório online conectado: {planilha}")

    def _enviar_pendentes(self, silencioso: bool = False, diario: bool = False) -> None:
        if not self._ler_campos():
            return
        if not relatorio_online.configurado(self.dados):
            self._dizer("Configure URL, token e ative o envio primeiro.", erro=True)
            return
        self._dizer("Enviando as guias que faltam...")
        self._executar(
            lambda: self._sincronizar(diario),
            lambda resumo, erro: self._depois_envio(resumo, erro, silencioso),
        )

    def _sincronizar(self, diario: bool = False) -> dict:
        return relatorio_online.sincronizar(
            DADOS_DIR,
            self.app.config.indice_guias if self.app.config else None,
            DADOS_DIR,
            somente_anteriores=diario,
        )

    def _depois_envio(self, resumo: dict, erro: str, silencioso: bool) -> None:
        self.dados = relatorio_online.carregar(DADOS_DIR)
        self._atualizar_status()
        if erro:
            self._dizer(f"Não consegui enviar agora: {erro}", erro=True)
            return
        enviados = int(resumo.get("enviados") or 0)
        pendentes = int(resumo.get("pendentes") or 0)
        adiados = int(resumo.get("adiados") or 0)
        if enviados:
            self._dizer(
                f"{enviados} guia(s) enviadas para a planilha."
                + (f" {pendentes} ainda pendente(s)." if pendentes else "")
                + (f" {adiados} de hoje entram no envio da virada." if adiados else "")
            )
            self.app._log(f"Relatório online: {enviados} guia(s) enviadas.")
        elif pendentes:
            self._dizer(f"{pendentes} guia(s) pendentes; tente de novo em instantes.")
        elif adiados and not silencioso:
            self._dizer(
                f"Nada a enviar agora; {adiados} guia(s) de hoje entram no "
                "envio da virada do dia."
            )
        elif not silencioso:
            self._dizer("Nada novo para enviar.")

    def _abrir_planilha(self) -> None:
        if not self._ler_campos():
            return
        self._dizer("Buscando o endereço da planilha...")
        self._executar(
            lambda: relatorio_online.testar_conexao(DADOS_DIR),
            self._depois_abrir_planilha,
        )

    def _depois_abrir_planilha(self, planilha: str, erro: str) -> None:
        if erro:
            self._dizer(f"Não consegui abrir a planilha: {erro}", erro=True)
            return
        self._dizer("Planilha aberta no navegador.")
        if planilha:
            webbrowser.open(planilha, new=2)

    def _instrucoes(self) -> None:
        guia = RECURSOS / "relatorio_online" / "LEIA-ME.txt"
        if guia.is_file():
            try:
                os.startfile(str(guia))
                return
            except OSError:
                pass
        messagebox.showinfo(
            "Como configurar",
            "1) Abra script.google.com, Novo projeto, e cole o Code.gs.\n"
            "2) Troque TROQUE-ESTE-TOKEN por uma senha comprida.\n"
            "3) Implantar > Nova implantação > Aplicativo da web\n"
            "   (executar como Eu; acesso Qualquer pessoa).\n"
            "4) Copie a URL /exec e o token para esta tela em todos os PCs.\n"
            "A planilha é criada sozinha no seu Drive.",
            parent=self,
        )

    def _exportar_config(self) -> None:
        if not self._ler_campos():
            return
        if not relatorio_online.configurado(self.dados):
            self._dizer(
                "Configure, ative e teste antes de exportar a configuração.",
                erro=True,
            )
            return
        destino = filedialog.asksaveasfilename(
            parent=self,
            title="Salvar configuração do relatório online",
            initialdir=str(DADOS_DIR),
            initialfile="relatorio_online_config.json",
            defaultextension=".json",
            filetypes=[("Configuração", "*.json")],
        )
        if not destino:
            return
        try:
            relatorio_online.exportar_config(DADOS_DIR, destino)
        except relatorio_online.ErroOnline as erro:
            messagebox.showerror("Relatório online", str(erro), parent=self)
            return
        self._dizer(
            f"Configuração salva em {destino}. Leve o arquivo aos outros "
            "computadores e use 'Importar configuração'."
        )
        self.app._log(f"Relatório online: configuração exportada para {destino}.")

    def _importar_config(self) -> None:
        origem = filedialog.askopenfilename(
            parent=self,
            title="Abrir configuração do relatório online",
            initialdir=str(DADOS_DIR),
            filetypes=[
                ("Configuração", "*.json"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not origem:
            return
        try:
            dados = relatorio_online.importar_config(origem, DADOS_DIR)
        except relatorio_online.ErroOnline as erro:
            messagebox.showerror("Relatório online", str(erro), parent=self)
            return
        self.dados = dados
        self.var_url.set(dados["url"])
        self.var_token.set(dados["token"])
        self.var_ativo.set(True)
        self.var_computador.set(dados["computador"])
        self._atualizar_status()
        self.app._log("Relatório online: configuração importada.")
        self._dizer("Configuração importada. Testando a conexão...")
        self._executar(self._testar_conexao, self._depois_testar)

    def _executar(self, tarefa, retorno) -> None:
        if self._ocupado:
            return
        self._ocupado = True

        def trabalhar() -> None:
            resultado = None
            erro = ""
            try:
                resultado = tarefa()
            except Exception as falha:
                erro = str(falha)
            self.after(0, lambda: terminar(resultado, erro))

        def terminar(resultado, erro: str) -> None:
            self._ocupado = False
            retorno(resultado, erro)

        threading.Thread(target=trabalhar, daemon=True).start()

    def _baixar(self) -> None:
        if not self._ler_campos():
            return
        if not relatorio_online.configurado(self.dados):
            self._dizer("Configure URL, token e ative o envio primeiro.", erro=True)
            return
        rotulo = self.var_mes.get().strip()
        try:
            inicio = datetime.strptime(rotulo, "%m/%Y").date().replace(day=1)
        except ValueError:
            self._dizer("Escolha um mês válido.", erro=True)
            return
        if inicio.month == 12:
            seguinte = inicio.replace(year=inicio.year + 1, month=1)
        else:
            seguinte = inicio.replace(month=inicio.month + 1)
        fim = seguinte - timedelta(days=1)
        de = inicio.strftime("%Y-%m-%d")
        ate = fim.strftime("%Y-%m-%d")
        ambiente = "1"
        self.btn_baixar.configure(state="disabled")
        self._dizer(f"Buscando as guias de {rotulo} na planilha...")

        def buscar():
            return relatorio_online.baixar(DADOS_DIR, de, ate, ambiente)

        def pronto(resultado, erro: str) -> None:
            self.btn_baixar.configure(state="normal")
            if erro:
                self._dizer(f"Não consegui baixar o relatório: {erro}", erro=True)
                return
            registros, meta = resultado
            if not registros:
                self._dizer(f"Nenhuma guia encontrada em {rotulo} na planilha.")
                return
            linhas = []
            for registro in registros:
                linhas.append(
                    {
                        "data": f"{registro['data']}T00:00:00",
                        "ambiente": "Produção",
                        "uf": registro["uf"],
                        "cte": registro["cte"],
                        "valor": _formatar_moeda(registro["valor"]),
                        "valor_num": registro["valor"],
                        "valor_mercadoria_num": registro.get("valor_mercadoria", 0),
                        "valor_cte_num": registro.get("valor_cte", 0),
                        "documento": registro["computador"],
                        "pdf": "",
                    }
                )
            self._salvar_relatorio(rotulo, linhas, meta)

        self._executar(buscar, pronto)

    def _salvar_relatorio(self, rotulo: str, linhas: list[dict], meta: dict) -> None:
        destino = filedialog.asksaveasfilename(
            parent=self,
            title="Salvar relatório mensal online",
            initialdir=str(self.app._pasta_guias()),
            initialfile=f"Relatorio mensal online {rotulo.replace('/', '-')}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel", "*.xlsx"), ("Relatório PDF", "*.pdf")],
        )
        if not destino:
            self._dizer("Download cancelado.")
            return
        try:
            if destino.lower().endswith(".pdf"):
                exportar_relatorio_pdf(Path(destino), rotulo, linhas)
            else:
                exportar_relatorio_excel(Path(destino), rotulo, linhas)
        except (OSError, ImportError, ValueError) as erro:
            messagebox.showerror(
                "Relatório online",
                f"Não foi possível salvar o relatório: {erro}",
                parent=self,
            )
            return
        total = sum(linha["valor_num"] for linha in linhas)
        self._dizer(
            f"{len(linhas)} guia(s) de {rotulo} · total {_formatar_moeda(total)}. "
            f"Salvo em {destino}"
        )
        self.app._log(
            f"Relatório mensal online ({rotulo}) salvo: {destino} "
            f"({len(linhas)} guia(s))."
        )
        if meta.get("planilha"):
            self.app._log(f"Planilha do relatório: {meta['planilha']}")


class AppGNRE:
    def __init__(self, root: tk.Tk):
        self.root = root

        self.config: ConfigGNRE | None = None
        self.certificado = None
        self.dados: DadosCTe | None = None
        self.arquivo_lido: str | None = None
        self.arquivos: list[str] = []
        self.arquivos_lidos: dict[str, DadosCTe] = {}
        self.resultado: ResultadoEmissao | None = None
        self.pdf_path: Path | None = None
        self.em_execucao = False
        self.fila: queue.Queue = queue.Queue()
        self._pdf_retry_id = 0
        self._monitor_recibo = ""
        self._lote_info: tuple[int, int] | None = None
        # CT-es com o robô do site emitindo agora: um novo "Emitir" enquanto o
        # PDF não chega não pode gerar um lote paralelo (caso 4467, 10/12).
        self._site_em_curso: dict[str, float] = {}
        self._site_em_curso_lock = threading.Lock()
        # Diagnóstico UF (comunicação/requisição no portal) com cache curto.
        self._uf_diagnostico: dict[str, tuple[float, tuple[str, str] | None]] = {}
        self._uf_diagnostico_lock = threading.Lock()
        # Certificado que respondeu primeiro na corrida (ambiente, UF).
        self._cert_rapido: dict[tuple[str, str], tuple[float, int]] = {}
        self._cert_rapido_lock = threading.Lock()
        self._lateral_aberta = False
        try:
            self._portal_visivel = bool(self._ler_estado_ui().get("portal_visivel"))
        except Exception:
            self._portal_visivel = False
        self.modo_entrada = "numero"
        self.chaves: list[dict] = []
        self.xml_dir = DADOS_DIR / "xmls"
        self._ultima_distribuicao = 0.0
        self._fila_chaves: queue.Queue = queue.Queue()
        self._worker_chaves = threading.Thread(
            target=self._baixar_chaves, daemon=True
        )
        self._worker_chaves.start()

        self.var_arquivo = tk.StringVar()
        self.var_chave = tk.StringVar()
        self.var_pdf = tk.StringVar()
        self.var_modo = tk.StringVar(value="unica")
        self.var_cte = tk.StringVar()
        self.var_uf = tk.StringVar()
        self.var_valor = tk.StringVar()
        self.var_vencimento = tk.StringVar(value=vencimento_padrao().strftime("%d/%m/%Y"))
        self.var_pagamento = tk.StringVar(value=date.today().strftime("%d/%m/%Y"))
        self.var_ambiente = tk.StringVar(value="2")
        self.var_status = tk.StringVar(value="Pronto.")

        self._montar_tela()
        self._carregar_contexto()
        self.root.after(120, self._processar_fila)
        self.root.after(5000, self._checagem_inicial)
        self.root.after(3000, self._relatorio_online_ao_abrir)
        self.root.protocol("WM_DELETE_WINDOW", self._fechar)

    # ------------------------------------------------------------------
    # tela
    # ------------------------------------------------------------------

    def _montar_tela(self) -> None:
        self.fonte = _fonte_preferida("Segoe UI Variable Text", "Segoe UI", "Tahoma")
        fonte_titulo = _fonte_preferida("Segoe UI Variable Display", "Segoe UI", "Tahoma")
        fonte_mono = _fonte_preferida("Cascadia Mono", "Consolas", "Courier New")

        self._ajustar_janela()
        estilo = ttkb.Style()
        _tema_erp(estilo)
        self._configurar_estilos(estilo)
        self.root.configure(bg=FUNDO)

        Quadro(self.root, bg=ACENTO, height=2).pack(fill="x", side="top")
        self._barra_topo(fonte_titulo)
        Quadro(self.root, bg=BORDA, height=1).pack(fill="x", side="top")
        self._barra_status()

        corpo = Quadro(self.root, bg=FUNDO)
        corpo.pack(fill="both", expand=True)
        self._barra_lateral(corpo)
        moldura = Quadro(corpo, bg=FUNDO)
        moldura.pack(side="left", fill="both", expand=True, padx=16, pady=(8, 6))

        self._montar_abas(moldura)
        self.pagina_nova = Quadro(moldura, bg=FUNDO)
        self.pagina_monitor = Quadro(moldura, bg=FUNDO)
        self._aba_atual = "nova"
        self.pagina_nova.pack(fill="both", expand=True)

        cartao_cte = self._cartao(
            self.pagina_nova, "CT-e autorizado", "informe o número, o XML ou o PDF"
        )
        linha_abas = Quadro(cartao_cte, bg=CARTAO)
        linha_abas.pack(fill="x", pady=(0, 5))
        self.btn_aba_numero = ttk.Button(
            linha_abas,
            text="Número do CT-e",
            style="AbaAtiva.TButton",
            command=lambda: self._trocar_aba("numero"),
        )
        self.btn_aba_numero.pack(side="left")
        self.btn_aba_xml = ttk.Button(
            linha_abas,
            text="XML",
            style="Aba.TButton",
            command=lambda: self._trocar_aba("xml"),
        )
        self.btn_aba_xml.pack(side="left", padx=(4, 0))
        self.btn_aba_pdf = ttk.Button(
            linha_abas,
            text="PDF",
            style="Aba.TButton",
            command=lambda: self._trocar_aba("pdf"),
        )
        self.btn_aba_pdf.pack(side="left", padx=(4, 0))
        self.legenda_aba = Rotulo(
            linha_abas,
            text="Informe o número do CT-e autorizado.",
            bg=CARTAO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
        )
        self.legenda_aba.pack(side="right")

        linha_modo = Quadro(cartao_cte, bg=CARTAO)
        linha_modo.pack(fill="x", pady=(0, 5))
        ttk.Label(linha_modo, text="Modo:", style="Legenda.TLabel").pack(
            side="left", padx=(0, 8)
        )
        ttkb.Radiobutton(
            linha_modo,
            text="Gerar GNRE única",
            value="unica",
            variable=self.var_modo,
            bootstyle="primary",
        ).pack(side="left")
        ttkb.Radiobutton(
            linha_modo,
            text="Gerar várias GNRE",
            value="varias",
            variable=self.var_modo,
            bootstyle="primary",
        ).pack(side="left", padx=(14, 0))

        self.painel_numero = Quadro(cartao_cte, bg=CARTAO)
        self.painel_numero.pack(fill="x")
        linha_numero = Quadro(self.painel_numero, bg=CARTAO)
        linha_numero.pack(fill="x")
        self.entrada_numero = ttkb.Entry(
            linha_numero, textvariable=self.var_chave, style="Campo.TEntry"
        )
        self.entrada_numero.pack(side="left", fill="x", expand=True)
        self.entrada_numero.bind(
            "<Return>", lambda _evento: self._adicionar_numero()
        )
        ttkb.Button(
            linha_numero,
            text="Adicionar",
            bootstyle="secondary",
            command=self._adicionar_numero,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            linha_numero,
            text="Remover",
            bootstyle="secondary",
            command=self._remover_chave,
        ).pack(side="left", padx=(4, 0))
        ttkb.Button(
            linha_numero,
            text="Limpar",
            bootstyle="secondary",
            command=self._limpar_chaves,
        ).pack(side="left", padx=(4, 0))

        caixa_lista = Quadro(self.painel_numero, bg=CARTAO)
        self.caixa_lista = caixa_lista
        self.lista_chaves = ttk.Treeview(
            caixa_lista,
            columns=("chave", "situacao"),
            show="",
            height=1,
            selectmode="browse",
            style="Chaves.Treeview",
        )
        self.lista_chaves.column("chave", width=350, anchor="w")
        self.lista_chaves.column("situacao", width=190, anchor="w", stretch=True)
        barra_lista = ttk.Scrollbar(
            caixa_lista, orient="vertical", command=self.lista_chaves.yview
        )
        self.lista_chaves.configure(yscrollcommand=barra_lista.set)
        self.lista_chaves.pack(side="left", fill="x", expand=True)
        barra_lista.pack(side="left", fill="y")
        self.lista_chaves.tag_configure("pendente", foreground=ALERTA)
        self.lista_chaves.tag_configure("pronto", foreground=SUCESSO)
        self.lista_chaves.tag_configure("erro", foreground=PERIGO)

        self.painel_xml = Quadro(cartao_cte, bg=CARTAO)
        linha_cte = Quadro(self.painel_xml, bg=CARTAO)
        linha_cte.pack(fill="x")
        self.entrada_arquivo = ttkb.Entry(
            linha_cte, textvariable=self.var_arquivo, style="Campo.TEntry"
        )
        self.entrada_arquivo.pack(side="left", fill="x", expand=True)
        self.entrada_arquivo.bind("<Return>", lambda _evento: self._ler_cte())
        ttkb.Button(
            linha_cte,
            text="Procurar",
            bootstyle="secondary",
            command=self._procurar,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            linha_cte,
            text="Ler e conferir",
            bootstyle="secondary",
            command=self._ler_cte,
        ).pack(side="left", padx=(8, 0))

        self.painel_pdf = Quadro(cartao_cte, bg=CARTAO)
        linha_pdf = Quadro(self.painel_pdf, bg=CARTAO)
        linha_pdf.pack(fill="x")
        self.entrada_pdf = ttkb.Entry(
            linha_pdf, textvariable=self.var_pdf, style="Campo.TEntry"
        )
        self.entrada_pdf.pack(side="left", fill="x", expand=True)
        self.entrada_pdf.bind("<Return>", lambda _evento: self._ler_pdf())
        ttkb.Button(
            linha_pdf,
            text="Procurar",
            bootstyle="secondary",
            command=self._procurar_pdf,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            linha_pdf,
            text="Ler e conferir",
            bootstyle="secondary",
            command=self._ler_pdf,
        ).pack(side="left", padx=(8, 0))

        cartao_dados = self._cartao(
            self.pagina_nova, "Dados da guia", "confira antes de emitir"
        )
        grade = Quadro(cartao_dados, bg=CARTAO)
        grade.pack(fill="x")
        self._campo(grade, 0, "CT-e", self.var_cte, 16)
        self.entrada_uf = self._campo(grade, 1, "UF favorecida", self.var_uf, 8)
        self._campo(grade, 2, "Valor da guia", self.var_valor, 16)
        self._campo(grade, 3, "Vencimento", self.var_vencimento, 13)
        self._campo(grade, 4, "Pagamento", self.var_pagamento, 13)

        linha_acao = Quadro(cartao_dados, bg=CARTAO)
        linha_acao.pack(fill="x", pady=(9, 0))
        self.btn_emitir = ttk.Button(
            linha_acao,
            text="Emitir guia",
            style="Acao.TButton",
            command=self._emitir,
        )
        self.btn_emitir.pack(side="right")
        ttk.Label(
            linha_acao, text="Ambiente:", style="Valor.TLabel"
        ).pack(side="left", padx=(0, 10))
        ttkb.Radiobutton(
            linha_acao,
            text="Homologação (teste)",
            value="2",
            variable=self.var_ambiente,
            bootstyle="primary",
        ).pack(side="left")
        ttkb.Radiobutton(
            linha_acao,
            text="Produção (guia real)",
            value="1",
            variable=self.var_ambiente,
            bootstyle="primary",
        ).pack(side="left", padx=(14, 0))

        self._borda_guias = Quadro(self.pagina_monitor, bg=BORDA)
        self._borda_guias.pack(fill="both", expand=True)
        miolo_guias = Quadro(self._borda_guias, bg=CARTAO)
        miolo_guias.pack(fill="both", expand=True, padx=1, pady=1)
        cabecalho_guias = Quadro(miolo_guias, bg=CARTAO)
        cabecalho_guias.pack(fill="x", padx=12, pady=(7, 5))
        titulo_guias = Rotulo(
            cabecalho_guias,
            text="Guias em acompanhamento",
            bg=CARTAO,
            fg=TEXTO,
            font=(self.fonte, 9, "bold"),
        )
        titulo_guias.pack(side="left")
        ttkb.Button(
            cabecalho_guias,
            text="Fechar aba",
            bootstyle="secondary-outline",
            command=self._fechar_aba_monitor,
        ).pack(side="right")
        self._lbl_painel_guias = Rotulo(
            cabecalho_guias,
            text="o portal conclui e o PDF abre sozinho",
            bg=CARTAO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
        )
        self._lbl_painel_guias.pack(side="right", padx=(0, 10))
        Quadro(miolo_guias, bg="#E7E8E9", height=1).pack(fill="x")
        self._conteudo_guias = Quadro(miolo_guias, bg=CARTAO)
        self._conteudo_guias.pack(fill="both", expand=True, padx=12, pady=(6, 7))
        self.painel_guias = PainelGuias(self._conteudo_guias, self)
        self.painel_guias.pack(fill="both", expand=True)

        cartao_log = self._cartao(
            self.pagina_nova,
            "Registro",
            "cada etapa registrada com horário",
            expande=True,
        )
        self._borda_log = cartao_log.master.master
        caixa_log = Quadro(cartao_log, bg=CARTAO)
        caixa_log.pack(fill="both", expand=True)
        self.txt_log = CaixaTexto(
            caixa_log,
            height=3,
            font=(fonte_mono, 9),
            wrap="word",
            state="disabled",
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDA,
            highlightcolor=BORDA,
            bg="#F2F3F3",
            fg="#2B2B2B",
            padx=9,
            pady=5,
            spacing1=0,
            spacing3=2,
            cursor="arrow",
            insertbackground=TEXTO,
            selectbackground="#CCEBEB",
            selectforeground=TEXTO,
        )
        recuo = tkfont.Font(root=self.root, family=fonte_mono, size=9).measure(
            "00:00   "
        )
        self.txt_log.tag_configure("hora", foreground="#8C8C8C")
        self.txt_log.tag_configure(
            "titulo",
            foreground=ACENTO_ESCURO,
            font=(fonte_mono, 9, "bold"),
            lmargin2=recuo,
        )
        self.txt_log.tag_configure(
            "recibo",
            foreground=ACENTO_ESCURO,
            font=(fonte_mono, 9, "bold"),
            lmargin2=recuo,
        )
        self.txt_log.tag_configure("aviso", foreground=ALERTA, lmargin2=recuo)
        self.txt_log.tag_configure(
            "erro", foreground=PERIGO, font=(fonte_mono, 9, "bold"), lmargin2=recuo
        )
        self.txt_log.tag_configure("ok", foreground=SUCESSO, lmargin2=recuo)
        self.txt_log.tag_configure("info", foreground="#2B2B2B", lmargin2=recuo)
        self.txt_log.tag_configure(
            "espaco", font=(fonte_mono, 3), spacing1=0, spacing3=3
        )
        barra = ttkb.Scrollbar(
            caixa_log, command=self.txt_log.yview, bootstyle="secondary-round"
        )
        self.txt_log.configure(yscrollcommand=barra.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y", padx=(2, 0))

        self.var_modo.trace_add("write", lambda *_args: self._mudar_modo())
        self.root.bind("<Control-o>", lambda _evento: self._procurar())

    def _barra_status(self) -> None:
        Quadro(self.root, bg=BORDA, height=1).pack(fill="x", side="bottom")
        rodape = Quadro(self.root, bg=FUNDO)
        rodape.pack(fill="x", side="bottom")
        self.lbl_status = Rotulo(
            rodape,
            text="●  Pronto.",
            bg=FUNDO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
            anchor="w",
            justify="left",
        )
        self.lbl_status.pack(side="left", fill="x", expand=True, padx=(14, 6), pady=3)
        Rotulo(
            rodape,
            text=f"v{VERSAO}",
            bg=FUNDO,
            fg="#9A9A9A",
            font=(self.fonte, 8),
        ).pack(side="right", padx=(0, 14), pady=3)
        self.var_status.trace_add("write", lambda *_args: self._pintar_status())
        self._pintar_status()

    def _area_util(self) -> tuple[int, int, int, int]:
        try:
            import ctypes
            from ctypes import wintypes

            retangulo = wintypes.RECT()
            ctypes.windll.user32.SystemParametersInfoW(
                0x0030, 0, ctypes.byref(retangulo), 0
            )
            if retangulo.right > retangulo.left and retangulo.bottom > retangulo.top:
                return (
                    retangulo.left,
                    retangulo.top,
                    retangulo.right - retangulo.left,
                    retangulo.bottom - retangulo.top,
                )
        except Exception:
            pass
        return (
            0,
            0,
            self.root.winfo_screenwidth(),
            self.root.winfo_screenheight(),
        )

    def _ajustar_janela(self) -> None:
        self.root.configure(bg=FUNDO)
        self.root.title(f"{NOME} v{VERSAO}")
        try:
            self.root.iconbitmap(str(ICONE_PATH))
            self.root.iconbitmap(default=str(ICONE_PATH))
        except tk.TclError:
            try:
                self._icone_png = tk.PhotoImage(file=str(ICONE_PNG))
                self.root.iconphoto(True, self._icone_png)
            except tk.TclError:
                pass
        escala = float(self.root.tk.call("tk", "scaling")) / 1.3349
        area_x, area_y, area_largura, area_altura = self._area_util()
        largura = min(int(800 * escala), area_largura - 40)
        altura = min(int(690 * escala), area_altura - 40)
        largura_minima = min(int(748 * escala), largura)
        altura_minima = min(int(650 * escala), altura)
        self.root.minsize(largura_minima, altura_minima)
        x = area_x + max(0, (area_largura - largura) // 2)
        y = area_y + max(0, (area_altura - altura) // 2)

        salva = self._estado_janela()
        if salva is not None:
            largura_salva, altura_salva, x_salvo, y_salvo, zoom = salva
            largura = max(largura_minima, min(largura_salva, area_largura))
            altura = max(altura_minima, min(altura_salva, area_altura))
            x = max(area_x, min(x_salvo, area_x + area_largura - largura))
            y = max(area_y, min(y_salvo, area_y + area_altura - altura))
        else:
            zoom = False

        self.root.geometry(f"{largura}x{altura}+{x}+{y}")
        if zoom:
            self.root.state("zoomed")

    def _estado_janela(self) -> tuple[int, int, int, int, bool] | None:
        try:
            dados = json.loads(UI_STATE_PATH.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        combinacao = re.fullmatch(
            r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", str(dados.get("geometry", ""))
        )
        if not combinacao:
            return None
        largura, altura, x, y = (int(valor) for valor in combinacao.groups())
        return largura, altura, x, y, bool(dados.get("zoom"))

    def _ler_estado_ui(self) -> dict:
        try:
            dados = json.loads(UI_STATE_PATH.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
        return dados if isinstance(dados, dict) else {}

    def _gravar_estado_ui(self, **campos) -> None:
        dados = self._ler_estado_ui()
        dados.update(campos)
        try:
            UI_STATE_PATH.write_text(json.dumps(dados), encoding="utf-8")
        except OSError:
            pass

    def _pasta_dialogo(self, chave: str, padrao: Path | None = None) -> str:
        """Última pasta usada nos diálogos do próprio app; nunca a de outro programa."""
        pasta = Path(str(self._ler_estado_ui().get(chave) or ""))
        if pasta.is_dir():
            return str(pasta)
        return str(padrao) if padrao is not None and padrao.is_dir() else ""

    def _lembrar_pasta(self, chave: str, arquivo: str) -> None:
        pasta = str(Path(arquivo).expanduser().parent)
        if self._ler_estado_ui().get(chave) != pasta:
            self._gravar_estado_ui(**{chave: pasta})

    def _salvar_estado_janela(self) -> None:
        try:
            geometria = self.root.geometry()
            zoom = self.root.state() == "zoomed"
        except tk.TclError:
            return
        self._gravar_estado_ui(geometry=geometria, zoom=zoom)

    def _configurar_estilos(self, estilo: "ttkb.Style") -> None:
        fonte = self.fonte
        estilo.configure(
            ".", font=(fonte, 10), background=CARTAO, foreground=TEXTO, focuscolor=CARTAO
        )
        estilo.configure(
            "Secao.TLabel", background=CARTAO, foreground=TEXTO, font=(fonte, 10, "bold")
        )
        estilo.configure(
            "Legenda.TLabel", background=CARTAO, foreground=TEXTO_SUAVE, font=(fonte, 8)
        )
        estilo.configure(
            "Valor.TLabel", background=CARTAO, foreground=TEXTO, font=(fonte, 9, "bold")
        )

        # Botões e seletores usam os estilos do tema ttkbootstrap; aqui só
        # ajustamos tipografia e espaçamento para o layout compacto do ERP.
        estilo.configure(
            "primary.TButton", font=(fonte, 9, "bold"), padding=(16, 6)
        )
        estilo.configure(
            "secondary.TButton",
            background="#E1E1E1",
            foreground=TEXTO,
            bordercolor="#ADADAD",
            lightcolor="#FBFBFB",
            darkcolor="#C4C4C4",
            relief="flat",
            font=(fonte, 9),
            padding=(10, 4),
        )
        estilo.map(
            "secondary.TButton",
            background=[
                ("disabled", "#F0F0F0"),
                ("pressed", "#D2D2D2"),
                ("active", "#E9E9E9"),
            ],
            foreground=[("disabled", "#A6A6A6")],
            bordercolor=[("disabled", "#C8C8C8"), ("active", "#8C8C8C")],
        )
        estilo.configure(
            "Acao.TButton",
            background="#E1E1E1",
            foreground=TEXTO,
            bordercolor="#A9A9A9",
            lightcolor="#FBFBFB",
            darkcolor="#C4C4C4",
            relief="flat",
            font=(fonte, 9, "bold"),
            padding=(14, 6),
        )
        estilo.map(
            "Acao.TButton",
            background=[
                ("disabled", "#F0F0F0"),
                ("pressed", "#CFCFCF"),
                ("active", "#D8D8D8"),
            ],
            foreground=[("disabled", "#A6A6A6")],
            bordercolor=[("disabled", "#C8C8C8"), ("active", "#8C8C8C")],
        )
        estilo.configure(
            "Campo.TEntry",
            fieldbackground="#F3F4F4",
            foreground=TEXTO,
            bordercolor="#D8D9DA",
            lightcolor="#F3F4F4",
            darkcolor="#F3F4F4",
            padding=(7, 6),
        )
        estilo.map(
            "Campo.TEntry",
            bordercolor=[("focus", ACENTO)],
            lightcolor=[("focus", ACENTO)],
        )
        estilo.configure(
            "Leitura.TEntry",
            fieldbackground="#E9EAEA",
            foreground="#2B2B2B",
            bordercolor="#DBDCDD",
            lightcolor="#E9EAEA",
            darkcolor="#E9EAEA",
            padding=(7, 6),
            relief="flat",
        )
        estilo.configure("primary.TRadiobutton", font=(fonte, 9), padding=(0, 2))
        estilo.configure("primary.TCheckbutton", font=(fonte, 9))

        # Abas segmentadas do cartão do CT-e (XML / Chave).
        estilo.configure(
            "Aba.TButton",
            background="#E7E8E9",
            foreground=TEXTO_SUAVE,
            bordercolor="#CFD0D1",
            lightcolor="#F0F1F1",
            darkcolor="#D6D7D8",
            relief="flat",
            font=(fonte, 9),
            padding=(16, 5),
        )
        estilo.map(
            "Aba.TButton",
            background=[("active", "#EDEEEE"), ("pressed", "#DEDFDF")],
        )
        estilo.configure(
            "AbaAtiva.TButton",
            background=CARTAO,
            foreground=ACENTO,
            bordercolor=ACENTO,
            lightcolor=CARTAO,
            darkcolor=CARTAO,
            relief="flat",
            font=(fonte, 9, "bold"),
            padding=(16, 5),
        )
        estilo.map(
            "AbaAtiva.TButton",
            background=[("active", CARTAO), ("pressed", CARTAO)],
            foreground=[("active", ACENTO_ESCURO)],
        )
        estilo.configure(
            "Chaves.Treeview",
            background=CARTAO,
            fieldbackground=CARTAO,
            foreground=TEXTO,
            bordercolor=BORDA,
            rowheight=19,
            font=(fonte, 8),
        )
        estilo.map(
            "Chaves.Treeview",
            background=[("selected", ACENTO_CLARO)],
            foreground=[("selected", "#FFFFFF")],
        )

    def _barra_topo(self, fonte_titulo: str) -> None:
        topo = Quadro(self.root, bg=FUNDO)
        topo.pack(fill="x", side="top")
        linha = Quadro(topo, bg=FUNDO)
        linha.pack(fill="x", padx=12, pady=7)

        self.btn_menu = AreaDesenho(
            linha,
            width=28,
            height=24,
            bg=FUNDO,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.btn_menu.pack(side="left")
        self._pintar_menu()
        self.btn_menu.bind("<Button-1>", lambda _evento: self._alternar_lateral())
        self.btn_menu.bind("<Enter>", lambda _evento: self._pintar_menu(hover=True))
        self.btn_menu.bind("<Leave>", lambda _evento: self._pintar_menu(hover=False))

        marca = Quadro(linha, bg=FUNDO)
        marca.pack(side="left", padx=(12, 0))
        self._logo_topo = self._carregar_logo(marca, 27)
        if self._logo_topo is not None:
            Rotulo(marca, image=self._logo_topo, bg=FUNDO).pack(anchor="w")
        else:
            Rotulo(
                marca,
                text=NOME,
                bg=FUNDO,
                fg=TEXTO,
                font=(fonte_titulo, 11, "bold"),
            ).pack(anchor="w")

        Rotulo(
            linha,
            text=f"GNRE 2.00 · v{VERSAO}",
            bg=FUNDO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 7),
        ).pack(side="right")

    def _carregar_logo(self, pai: tk.Widget, altura: int):
        try:
            from PIL import Image, ImageTk

            imagem = Image.open(LOGO_PATH)
            proporcao = altura / imagem.height
            imagem = imagem.resize(
                (max(1, int(imagem.width * proporcao)), altura), Image.LANCZOS
            )
            return ImageTk.PhotoImage(imagem, master=pai)
        except Exception:
            return None

    def _pintar_menu(self, hover: bool = False) -> None:
        fundo = "#E2E3E4" if hover else FUNDO
        if self._lateral_aberta:
            cor = ACENTO_ESCURO
        else:
            cor = TEXTO if hover else TEXTO_SUAVE
        self.btn_menu.configure(bg=fundo)
        self.btn_menu.delete("all")
        for y in (7, 12, 17):
            self.btn_menu.create_line(8, y, 22, y, fill=cor, width=2)

    def _alternar_lateral(self) -> None:
        if self._lateral_aberta:
            self._recolher_lateral()
        else:
            self._abrir_lateral()

    def _barra_lateral(self, pai: tk.Widget) -> None:
        self.alca = Quadro(pai, bg=ALCA, width=4)
        self.alca.pack(side="left", fill="y")
        self.alca.pack_propagate(False)

        self.lateral = Quadro(pai, bg=LATERAL, width=1)
        self.lateral.pack(side="left", fill="y")
        self.lateral.pack_propagate(False)
        self._lateral_aberta = False
        self._lateral_alvo = 1
        self._lateral_largura = 1
        self._lateral_animando = False

        conteudo = Quadro(self.lateral, bg=LATERAL)
        conteudo.pack(side="left", fill="both", expand=True)
        Quadro(self.lateral, bg="#C9CACB", width=1).pack(side="right", fill="y")

        self._grupo_lateral(conteudo, "EMISSÃO")
        self._item_lateral(conteudo, "Nova guia", self._focar_cte, ativo=True)
        self._item_lateral(
            conteudo, "Guias em acompanhamento", self._abrir_aba_monitor
        )
        self._item_lateral(conteudo, "Lote de XMLs", self._abrir_lote)
        self._item_lateral(
            conteudo, "Número do CT-e", lambda: self._trocar_aba("numero")
        )
        self._item_lateral(
            conteudo, "Consulta do CT-e no portal", self._abrir_consulta_cte
        )

        self._grupo_lateral(conteudo, "SISTEMA")
        self._item_lateral(
            conteudo, "Certificado digital", self._atualizar_certificado
        )
        self._item_lateral(conteudo, "Conta do portal Edocs", self._configurar_edocs)
        self._item_lateral(conteudo, "Histórico de guias", self._abrir_historico)
        self._item_lateral(
            conteudo, "Relatório mensal (online)", self._abrir_relatorio_online
        )
        self._item_lateral(conteudo, "Abrir pasta dos PDFs", self._abrir_pasta_guias)
        self._item_lateral(
            conteudo, "Definir pasta dos PDFs", self._definir_pasta_guias
        )
        self._item_lateral(conteudo, "Pasta de configuração", self._abrir_pasta_config)
        self._item_lateral(conteudo, "Verificar atualização", self._verificar_atualizacao)
        self.item_portal_visivel = self._item_lateral(
            conteudo, self._rotulo_portal_visivel(), self._alternar_portal_visivel
        )
        self._item_lateral(
            conteudo, "Portal: instalar navegador", self._instalar_navegador_portal
        )

        rodape = Quadro(conteudo, bg=LATERAL)
        rodape.pack(side="bottom", fill="x", padx=10, pady=10)
        cartao = Quadro(
            rodape,
            bg=CARTAO,
            highlightthickness=1,
            highlightbackground=BORDA,
            cursor="hand2",
        )
        cartao.pack(fill="x")
        dentro = Quadro(cartao, bg=CARTAO)
        dentro.pack(fill="x", padx=9, pady=7)
        cabecalho_cert = Quadro(dentro, bg=CARTAO)
        cabecalho_cert.pack(fill="x")
        Rotulo(
            cabecalho_cert,
            text="CERTIFICADO A1",
            bg=CARTAO,
            fg="#9A9A9A",
            font=(self.fonte, 7, "bold"),
        ).pack(side="left")
        self.lbl_cert_ponto = Rotulo(
            cabecalho_cert, text="●", bg=CARTAO, fg=TEXTO_SUAVE, font=(self.fonte, 7)
        )
        self.lbl_cert_ponto.pack(side="right")
        self.lbl_certificado = Rotulo(
            dentro,
            text="Carregando certificado...",
            bg=CARTAO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
            anchor="w",
            justify="left",
            wraplength=140,
        )
        self.lbl_certificado.pack(fill="x", pady=(3, 0))
        for alvo in (cartao, dentro, cabecalho_cert, self.lbl_certificado, self.lbl_cert_ponto):
            alvo.bind("<Button-1>", lambda _evento: self._atualizar_certificado())

    # A lateral é uma gaveta: abre e fecha apenas pelo clique no menu sanduíche.

    def _abrir_lateral(self) -> None:
        if self._lateral_alvo == 182:
            return
        self._lateral_alvo = 182
        self._lateral_aberta = True
        self._animar_lateral()
        self._pintar_menu()

    def _recolher_lateral(self) -> None:
        if self._lateral_alvo == 1:
            return
        self._lateral_alvo = 1
        self._lateral_aberta = False
        self._animar_lateral()
        self._pintar_menu()

    def _animar_lateral(self) -> None:
        if self._lateral_animando:
            return
        self._lateral_animando = True
        self._passo_lateral()

    def _passo_lateral(self) -> None:
        atual = self._lateral_largura
        alvo = self._lateral_alvo
        if atual == alvo:
            self._lateral_animando = False
            return
        passo = max(18, abs(alvo - atual) // 2)
        novo = min(atual + passo, alvo) if alvo > atual else max(atual - passo, alvo)
        self._lateral_largura = novo
        self.lateral.configure(width=max(novo, 1))
        self.root.after(10, self._passo_lateral)

    def _grupo_lateral(self, pai: tk.Widget, titulo: str) -> None:
        Rotulo(
            pai,
            text=titulo,
            bg=LATERAL,
            fg="#9A9A9A",
            font=(self.fonte, 7, "bold"),
            anchor="w",
        ).pack(fill="x", padx=14, pady=(14, 4))

    def _item_lateral(
        self, pai: tk.Widget, texto: str, comando, ativo: bool = False
    ) -> tk.Frame:
        fundo = "#EAF5F5" if ativo else LATERAL
        item = Quadro(pai, bg=fundo, cursor="hand2")
        item.pack(fill="x", padx=8, pady=1)
        marca = Quadro(item, bg=ACENTO if ativo else fundo, width=3)
        marca.pack(side="left", fill="y")
        rotulo = Rotulo(
            item,
            text=texto,
            bg=fundo,
            fg=ACENTO_ESCURO if ativo else "#333333",
            font=(self.fonte, 9, "bold" if ativo else "normal"),
            anchor="w",
            padx=7,
            pady=4,
        )
        rotulo.pack(side="left", fill="x", expand=True)

        def pintar(entrando: bool) -> None:
            if ativo:
                return
            cor = "#E7E8E9" if entrando else LATERAL
            item.configure(bg=cor)
            rotulo.configure(bg=cor)
            marca.configure(bg=ACENTO_CLARO if entrando else cor)

        for alvo in (item, rotulo):
            alvo.bind("<Button-1>", lambda _evento: comando())
            alvo.bind("<Enter>", lambda _evento: pintar(True))
            alvo.bind("<Leave>", lambda _evento: pintar(False))
        return item

    def _focar_cte(self) -> None:
        self._selecionar_aba("nova")
        if self.modo_entrada == "numero":
            self.entrada_numero.focus_set()
        elif self.modo_entrada == "pdf":
            self.entrada_pdf.focus_set()
        else:
            self.entrada_arquivo.focus_set()

    def _abrir_consulta_cte(self) -> None:
        """Abre o portal do CT-e com a chave copiada para o usuário baixar o XML."""
        chave = re.sub(r"\D", "", self.var_chave.get())
        if len(chave) != 44 and self.chaves:
            chave = self.chaves[-1]["chave"]
        endereco = (
            "https://www.cte.fazenda.gov.br/portal/"
            "consultaRecaptcha.aspx?tipoConsulta=complet"
        )
        if chave:
            try:
                validar_chave(chave)
            except Exception as erro:
                messagebox.showwarning("Chave inválida", str(erro))
                return
            self.root.clipboard_clear()
            self.root.clipboard_append(chave)
            self._log(
                f"Chave {self._formatar_chave(chave)} copiada para a área de "
                "transferência."
            )
        if not webbrowser.open(endereco):
            messagebox.showerror(
                "Portal do CT-e", "Não foi possível abrir o navegador."
            )
            return
        self._log(
            "Portal do CT-e aberto: cole a chave, resolva o captcha e baixe o "
            "XML com o certificado. Depois selecione o XML na aba XML."
        )

    def _abrir_historico(self) -> None:
        try:
            janela = getattr(self, "_janela_historico", None)
            if janela is not None and janela.winfo_exists():
                janela._carregar()
                janela.deiconify()
                janela.lift()
                janela.focus_force()
                return
            self._janela_historico = JanelaHistorico(self.root, self)
        except Exception as erro:
            messagebox.showerror(
                "Histórico", f"Não foi possível abrir o histórico: {erro}"
            )

    def _abrir_relatorio_online(self) -> None:
        try:
            janela = getattr(self, "_janela_relatorio_online", None)
            if janela is not None and janela.winfo_exists():
                janela.deiconify()
                janela.lift()
                janela.focus_force()
                return
            self._janela_relatorio_online = JanelaRelatorioOnline(self.root, self)
        except Exception as erro:
            messagebox.showerror(
                "Relatório online",
                f"Não foi possível abrir o relatório mensal online: {erro}",
            )

    def _relatorio_online_ao_abrir(self) -> None:
        """Primeira abertura do dia manda o dia anterior; agenda a meia-noite."""
        try:
            dados = relatorio_online.carregar(DADOS_DIR)
        except Exception:
            dados = {}
        if relatorio_online.configurado(dados):
            if dados.get("ultimo_envio_dia") != date.today().isoformat():
                self._sincronizar_relatorio_online(diario=True)
        self._agendar_relatorio_meia_noite()

    def _agendar_relatorio_meia_noite(self) -> None:
        agora = datetime.now()
        alvo = (agora + timedelta(days=1)).replace(
            hour=0, minute=0, second=10, microsecond=0
        )
        atraso = max(1000, int((alvo - agora).total_seconds() * 1000))
        self.root.after(atraso, self._relatorio_online_meia_noite)

    def _relatorio_online_meia_noite(self) -> None:
        self._sincronizar_relatorio_online(diario=True)
        self._agendar_relatorio_meia_noite()

    def _sincronizar_relatorio_online(
        self, silencioso: bool = True, diario: bool = False
    ) -> None:
        """Envia em segundo plano as guias ainda não enviadas para o Drive.

        No envio diário só saem as guias de dias anteriores; as de hoje
        entram na virada do dia.
        """
        if self.config is None:
            return
        try:
            dados = relatorio_online.carregar(DADOS_DIR)
        except Exception:
            return
        if not relatorio_online.configurado(dados):
            return

        def tarefa() -> None:
            try:
                resumo = relatorio_online.sincronizar(
                    DADOS_DIR,
                    self.config.indice_guias,
                    DADOS_DIR,
                    somente_anteriores=diario,
                )
            except Exception as erro:
                if not silencioso:
                    self.fila.put(("log", f"Relatório online: {erro}"))
                return
            if resumo.get("erro"):
                if not silencioso:
                    self.fila.put(("log", f"Relatório online: {resumo['erro']}"))
                return
            if diario:
                try:
                    relatorio_online.marcar_envio_diario(DADOS_DIR)
                except Exception:
                    pass
            if resumo.get("enviados"):
                self.fila.put(
                    (
                        "log",
                        f"Relatório online: {resumo['enviados']} guia(s) "
                        "enviadas para a planilha.",
                    )
                )
            elif not silencioso:
                self.fila.put(("log", "Relatório online: nada novo para enviar."))

        threading.Thread(target=tarefa, daemon=True).start()

    def _abrir_pasta_guias(self) -> None:
        try:
            pasta = self._pasta_guias()
            os.startfile(str(pasta))
        except OSError as erro:
            messagebox.showerror("Erro", f"Não foi possível abrir a pasta: {erro}")

    def _definir_pasta_guias(self) -> None:
        atual = self._pasta_guias()
        escolhida = filedialog.askdirectory(
            parent=self.root,
            title="Pasta onde os PDFs das guias serão salvos",
            initialdir=str(atual),
            mustexist=True,
        )
        if not escolhida:
            return
        destino = Path(escolhida).resolve()
        try:
            destino.mkdir(parents=True, exist_ok=True)
        except OSError as erro:
            messagebox.showerror(
                "Pasta das guias",
                f"Não foi possível usar {destino}.\n\n{erro}",
            )
            return
        try:
            bruto = (
                json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                if CONFIG_PATH.exists()
                else {}
            )
            bruto["pasta_guias"] = str(destino)
            temporario = CONFIG_PATH.with_name(CONFIG_PATH.name + ".tmp")
            temporario.write_text(
                json.dumps(bruto, ensure_ascii=False, indent=4) + "\n",
                encoding="utf-8",
            )
            os.replace(temporario, CONFIG_PATH)
        except (OSError, ValueError) as erro:
            messagebox.showerror(
                "Pasta das guias",
                f"Não foi possível gravar a configuração em {CONFIG_PATH}.\n\n{erro}",
            )
            return
        if self.config is not None:
            self.config.pasta_guias = destino
        self._log(
            f"Pasta dos PDFs definida: {destino}. Os XMLs de remessa continuam em "
            f"{self.config.pasta_saida if self.config else DADOS_DIR / 'guias'}."
        )
        self.var_status.set(f"PDFs das guias serão salvos em {destino}.")

    def _abrir_pasta_config(self) -> None:
        try:
            DADOS_DIR.mkdir(parents=True, exist_ok=True)
            os.startfile(str(DADOS_DIR))
        except OSError as erro:
            messagebox.showerror("Erro", f"Não foi possível abrir a pasta: {erro}")

    # ------------------------------------------------------------ abas
    def _montar_abas(self, pai: tk.Widget) -> None:
        barra = Quadro(pai, bg=FUNDO)
        barra.pack(fill="x", pady=(0, 6))
        # Com só "Nova guia" não há o que escolher: a barra fica oculta e só
        # aparece quando a aba de acompanhamento é aberta.
        self._barra_abas = barra
        self._aba_nova = self._criar_aba(
            barra, "Nova guia", lambda: self._selecionar_aba("nova")
        )
        self._aba_monitor = self._criar_aba(
            barra,
            "Guias em acompanhamento",
            lambda: self._selecionar_aba("monitor"),
            fechavel=True,
        )
        self._aba_monitor.pack_forget()
        self._aba_monitor_aberta = False
        Rotulo(
            barra,
            text="Emita a GNRE a partir do CT-e autorizado.",
            bg=FUNDO,
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
        ).pack(side="right", pady=5)
        barra.pack_forget()

    def _criar_aba(
        self, pai: tk.Widget, texto: str, comando, fechavel: bool = False
    ) -> Quadro:
        quadro = Quadro(
            pai,
            bg="#E7E8E9",
            highlightthickness=1,
            highlightbackground="#C9CACB",
            cursor="hand2",
        )
        quadro.pack(side="left", padx=(0, 2))
        quadro.rotulo = Rotulo(
            quadro,
            text=texto,
            bg="#E7E8E9",
            fg=TEXTO_SUAVE,
            font=(self.fonte, 9),
            cursor="hand2",
        )
        quadro.rotulo.pack(side="left", padx=(12, 12 if not fechavel else 6), pady=5)
        for alvo in (quadro, quadro.rotulo):
            alvo.bind("<Button-1>", lambda _evento: comando())
        quadro.fechar = None
        if fechavel:
            quadro.fechar = Rotulo(
                quadro,
                text="×",
                bg="#E7E8E9",
                fg=TEXTO_SUAVE,
                font=(self.fonte, 10),
                cursor="hand2",
            )
            quadro.fechar.pack(side="left", padx=(0, 8), pady=(1, 2))
            quadro.fechar.bind(
                "<Button-1>", lambda _evento: self._fechar_aba_monitor()
            )
        return quadro

    def _pintar_abas(self) -> None:
        for nome, quadro in (("nova", self._aba_nova), ("monitor", self._aba_monitor)):
            ativo = nome == self._aba_atual
            fundo = CARTAO if ativo else "#E7E8E9"
            quadro.configure(
                bg=fundo,
                highlightbackground=ACENTO if ativo else "#C9CACB",
            )
            quadro.rotulo.configure(
                bg=fundo,
                fg=ACENTO_ESCURO if ativo else TEXTO_SUAVE,
                font=(self.fonte, 9, "bold") if ativo else (self.fonte, 9),
            )
            if quadro.fechar is not None:
                quadro.fechar.configure(
                    bg=fundo, fg=ACENTO_ESCURO if ativo else TEXTO_SUAVE
                )

    def _selecionar_aba(self, nome: str) -> None:
        if nome == "monitor" and not self._aba_monitor_aberta:
            return
        self.pagina_nova.pack_forget()
        self.pagina_monitor.pack_forget()
        if nome == "monitor":
            self.pagina_monitor.pack(fill="both", expand=True)
        else:
            nome = "nova"
            self.pagina_nova.pack(fill="both", expand=True)
        self._aba_atual = nome
        self._pintar_abas()

    def _abrir_aba_monitor(self) -> None:
        if not self._aba_monitor_aberta:
            self._aba_monitor_aberta = True
            self._aba_monitor.pack(side="left", padx=(0, 2))
            self._barra_abas.pack(
                fill="x", pady=(0, 6), before=self.pagina_nova
            )
        self._selecionar_aba("monitor")

    def _fechar_aba_monitor(self) -> None:
        self._aba_monitor_aberta = False
        self._aba_monitor.pack_forget()
        self._barra_abas.pack_forget()
        if self._aba_atual == "monitor":
            self._selecionar_aba("nova")
        self._atualizar_resumo_guias()

    def _mostrar_painel_guias(self) -> None:
        self._abrir_aba_monitor()

    def _painel_guias_atualizado(self) -> None:
        self._atualizar_resumo_guias()

    def _atualizar_resumo_guias(self) -> None:
        total = len(self.painel_guias.acompanhamentos)
        prontas = sum(
            1 for item in self.painel_guias.acompanhamentos.values() if item.pronta
        )
        if total:
            texto = f"{total} guia(s)"
            if prontas:
                texto += f" · {prontas} pronta(s)"
        else:
            texto = "nenhuma guia no momento"
        self._lbl_painel_guias.configure(text=texto)
        titulo_aba = "Guias em acompanhamento"
        if total:
            titulo_aba += f" ({total})"
        self._aba_monitor.rotulo.configure(text=titulo_aba)

    def _notificar_guia(self, acompanhamento: Acompanhamento) -> None:
        """Abinha que sobe do rodapé quando a guia fica pronta."""
        antigo = getattr(self, "_aviso_guia", None)
        if antigo is not None and antigo.winfo_exists():
            antigo.destroy()
        caixa = Quadro(self.root, bg=SUCESSO)
        dentro = Quadro(caixa, bg="#FFFFFF")
        dentro.pack(fill="both", expand=True, padx=1, pady=1)
        texto = Quadro(dentro, bg="#FFFFFF")
        texto.pack(side="left", padx=(12, 10), pady=8)
        Rotulo(
            texto,
            text=f"Guia pronta — {acompanhamento.rotulo}",
            bg="#FFFFFF",
            fg=TEXTO,
            font=(self.fonte, 9, "bold"),
        ).pack(anchor="w")
        Rotulo(
            texto,
            text="PDF salvo na pasta das guias e aberto na tela.",
            bg="#FFFFFF",
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
        ).pack(anchor="w")
        acoes = Quadro(dentro, bg="#FFFFFF")
        acoes.pack(side="right", padx=8)
        ttkb.Button(
            acoes,
            text="Abrir PDF",
            bootstyle="secondary-outline",
            command=lambda: self._abrir_pdf(acompanhamento.destino)
            if acompanhamento.destino is not None
            else None,
        ).pack(side="left", padx=(0, 6), pady=8)
        self._aviso_guia = caixa
        caixa.place(relx=1.0, rely=1.0, anchor="se", x=-16, y=96)

        def subir(passo: int = 0) -> None:
            if not caixa.winfo_exists():
                return
            valores = (64, 44, 28, 16, 6, -4, -12)
            caixa.place_configure(y=valores[passo])
            if passo + 1 < len(valores):
                caixa.after(30, lambda: subir(passo + 1))

        def sair(passo: int = 0) -> None:
            if not caixa.winfo_exists():
                return
            valores = (-12, 8, 32, 62, 96)
            caixa.place_configure(y=valores[passo])
            if passo + 1 < len(valores):
                caixa.after(25, lambda: sair(passo + 1))
            else:
                caixa.destroy()

        ttkb.Button(
            acoes,
            text="Fechar",
            bootstyle="secondary-outline",
            command=sair,
        ).pack(side="left", pady=8)
        caixa.after(120, subir)
        caixa.after(9000, sair)

    def _notificar_duplicada(
        self, rotulo: str, recibo: str, numeros: list[str]
    ) -> None:
        """Abinha vermelha: o WS concluiu o lote depois da guia do site."""
        antigo = getattr(self, "_aviso_duplicada", None)
        if antigo is not None and antigo.winfo_exists():
            antigo.destroy()
        caixa = Quadro(self.root, bg=PERIGO)
        dentro = Quadro(caixa, bg="#FFFFFF")
        dentro.pack(fill="both", expand=True, padx=1, pady=1)
        texto = Quadro(dentro, bg="#FFFFFF")
        texto.pack(side="left", padx=(12, 10), pady=8)
        Rotulo(
            texto,
            text=f"Guia duplicada no WS — {rotulo} — NÃO PAGUE",
            bg="#FFFFFF",
            fg=PERIGO,
            font=(self.fonte, 9, "bold"),
        ).pack(anchor="w")
        Rotulo(
            texto,
            text=(
                f"O WS concluiu o lote (recibo {recibo}) depois da guia do site "
                f"e criou {', '.join(numeros)}. Peça o cancelamento na SEFAZ."
            ),
            bg="#FFFFFF",
            fg=TEXTO_SUAVE,
            font=(self.fonte, 8),
        ).pack(anchor="w")
        acoes = Quadro(dentro, bg="#FFFFFF")
        acoes.pack(side="right", padx=8)
        self._aviso_duplicada = caixa
        caixa.place(relx=1.0, rely=1.0, anchor="se", x=-16, y=96)

        def subir(passo: int = 0) -> None:
            if not caixa.winfo_exists():
                return
            valores = (64, 44, 28, 16, 6, -4, -12)
            caixa.place_configure(y=valores[passo])
            if passo + 1 < len(valores):
                caixa.after(30, lambda: subir(passo + 1))

        def sair(passo: int = 0) -> None:
            if not caixa.winfo_exists():
                return
            valores = (-12, 8, 32, 62, 96)
            caixa.place_configure(y=valores[passo])
            if passo + 1 < len(valores):
                caixa.after(25, lambda: sair(passo + 1))
            else:
                caixa.destroy()

        ttkb.Button(
            acoes,
            text="Fechar",
            bootstyle="secondary-outline",
            command=sair,
        ).pack(pady=8)
        caixa.after(120, subir)
        caixa.after(20000, sair)

    # ------------------------------------------------------------------
    # atualização interna pelo GitHub
    # ------------------------------------------------------------------

    def _checagem_inicial(self) -> None:
        # No código-fonte não há troca automática; a checagem é só do .exe.
        if not getattr(sys, "frozen", False):
            return
        from atualizador import ErroAtualizacao, comparar_versoes, consultar_ultima

        def tarefa() -> None:
            try:
                info = consultar_ultima()
            except ErroAtualizacao:
                return
            except Exception:
                return
            if comparar_versoes(info.versao, VERSAO) > 0:
                self.fila.put(("atualizacao_disponivel", info))

        threading.Thread(target=tarefa, daemon=True).start()

    def _verificar_atualizacao(self) -> None:
        from atualizador import ErroAtualizacao, consultar_ultima

        self.var_status.set("Consultando a última versão no GitHub...")
        self._log("Atualização: consultando a última versão publicada no GitHub.")

        def tarefa() -> None:
            try:
                info = consultar_ultima()
            except ErroAtualizacao as erro:
                self.fila.put(("atualizacao_erro", str(erro)))
                return
            except Exception as erro:  # rede/proxy inesperados
                self.fila.put(("atualizacao_erro", f"Falha inesperada: {erro}"))
                return
            self.fila.put(("atualizacao_consulta", info))

        threading.Thread(target=tarefa, daemon=True).start()

    def _avaliar_atualizacao(self, info) -> None:
        from atualizador import ErroAtualizacao, baixar, comparar_versoes

        if comparar_versoes(info.versao, VERSAO) <= 0:
            self.var_status.set(f"Atualização: v{VERSAO} é a versão mais recente.")
            self._log(f"Atualização: v{VERSAO} é a versão mais recente publicada.")
            messagebox.showinfo(
                "Atualização", f"Você já está na versão mais recente (v{VERSAO})."
            )
            return

        notas = (info.notas or "").strip()
        if len(notas) > 900:
            notas = notas[:900].rstrip() + "..."
        texto = f"Nova versão disponível: v{info.versao} (instalada: v{VERSAO})."
        if notas:
            texto += f"\n\n{notas}"
        texto += (
            "\n\nBaixar e instalar agora?\n"
            "O programa fecha, aplica a atualização e reabre sozinho. "
            "A configuração em Documentos\\ConfGNRE é mantida."
        )
        self._log(f"Atualização: v{info.versao} disponível (instalada v{VERSAO}).")
        if not messagebox.askyesno("Atualização", texto):
            self.var_status.set("Atualização adiada.")
            self._log(f"Atualização v{info.versao} adiada pelo usuário.")
            return

        self.var_status.set(f"Baixando a versão {info.versao}...")
        self._log(
            f"Atualização: baixando v{info.versao} "
            f"({info.tamanho / 1048576:.0f} MB) do GitHub."
        )
        ultimo = {"porcento": -1}

        def progresso(recebido: int, total: int) -> None:
            porcento = int(recebido * 100 / total) if total else 0
            if porcento != ultimo["porcento"]:
                ultimo["porcento"] = porcento
                self.fila.put(("atualizacao_progresso", porcento))

        def tarefa() -> None:
            try:
                caminho = baixar(info, progresso=progresso)
            except ErroAtualizacao as erro:
                self.fila.put(("atualizacao_erro", str(erro)))
                return
            except Exception as erro:
                self.fila.put(("atualizacao_erro", f"Falha inesperada no download: {erro}"))
                return
            self.fila.put(("atualizacao_baixada", (info, caminho)))

        threading.Thread(target=tarefa, daemon=True).start()

    def _instalar_atualizacao(self, info, caminho) -> None:
        from atualizador import ErroAtualizacao, instalar

        if not getattr(sys, "frozen", False):
            self.var_status.set("Atualização baixada; instalação manual no código-fonte.")
            self._log(f"Atualização v{info.versao} baixada em {caminho}.")
            messagebox.showinfo(
                "Atualização",
                f"A versão {info.versao} foi baixada em:\n{caminho}\n\n"
                "Como o app está rodando do código-fonte, a troca automática não se aplica.",
            )
            return
        if not messagebox.askyesno(
            "Atualização",
            f"A versão {info.versao} foi baixada e conferida.\n\n"
            "Fechar o programa agora para instalar? Ele reabre sozinho.",
        ):
            self.var_status.set("Atualização baixada; aplicada ao fechar.")
            self._log(f"Atualização v{info.versao} baixada; aplicação adiada.")
            return
        try:
            instalador = instalar(caminho, tipo=info.tipo)
        except ErroAtualizacao as erro:
            self.var_status.set("Falha ao preparar a atualização.")
            self._log(f"ERRO na atualização: {erro}")
            messagebox.showerror("Atualização", str(erro))
            return
        self.var_status.set(f"Instalando a versão {info.versao}...")
        self._log(
            f"Atualização: aplicando v{info.versao} ({instalador.name}). "
            "O programa vai fechar e reabrir já atualizado."
        )
        self.root.after(700, self.root.destroy)

    def _rotulo_portal_visivel(self) -> str:
        return (
            "Portal: navegador visível"
            if self._portal_visivel
            else "Portal: navegador oculto"
        )

    def _alternar_portal_visivel(self) -> None:
        self._portal_visivel = not self._portal_visivel
        self._gravar_estado_ui(portal_visivel=self._portal_visivel)
        estado = "visível" if self._portal_visivel else "oculto"
        try:
            for filho in self.item_portal_visivel.winfo_children():
                if isinstance(filho, Rotulo):
                    filho.configure(text=self._rotulo_portal_visivel())
        except (AttributeError, tk.TclError):
            pass
        self._log(
            f"Portal estadual: navegador {estado}. "
            "Se o portal pedir captcha, o navegador abre sozinho para você resolver."
        )
        self.var_status.set(f"Navegador do portal: {estado}.")

    def _instalar_navegador_portal(self) -> None:
        if portal_guia is None:
            messagebox.showerror("Portal", "O módulo dos portais estaduais não está disponível.")
            return
        from bypassguia import navegador

        nomes = ["firefox", "chromium"]
        try:
            from bypassguia.config import carregar

            cfg = carregar()
            nomes = [
                str(cfg.get("navegador_robo") or "firefox").strip().lower(),
                str(cfg.get("navegador_robo_estadual") or "chromium").strip().lower(),
            ]
        except Exception:
            pass
        nomes = list(dict.fromkeys(n for n in nomes if n in {"firefox", "chromium"}))
        rotulos = {
            "chromium": "Chromium (portais estaduais)",
        }
        # O robô do site nacional usa sempre o Firefox oficial instalado na
        # máquina; o Nightly embutido do Playwright não é baixado nem usado.
        firefox_ok = bool(navegador.firefox_oficial())
        if "firefox" in nomes and not firefox_ok:
            messagebox.showinfo(
                "Firefox",
                "O robô do site nacional usa o Firefox oficial instalado na "
                "máquina, e o Firefox não foi encontrado.\n\nVou abrir a página "
                "de download; instale o Firefox e tente de novo.",
            )
            try:
                webbrowser.open("https://www.mozilla.org/pt-BR/firefox/new/")
            except Exception:
                pass
        faltando = [
            n for n in nomes if n == "chromium" and not navegador.instalado(n)
        ]
        if not faltando:
            if "firefox" in nomes and firefox_ok:
                messagebox.showinfo(
                    "Navegador do portal",
                    "Os navegadores usados pelo robô (Firefox oficial e Chromium) "
                    "já estão instalados nesta máquina.",
                )
            return
        lista = "\n".join(f"- {rotulos[n]}" for n in faltando)
        if not messagebox.askyesno(
            "Navegador do portal",
            f"Baixar agora o(s) navegador(es) que falta(m) para o robô?\n\n{lista}\n\n"
            "É feito uma única vez por máquina (cerca de 90 MB o Firefox "
            "e 170 MB o Chromium).",
        ):
            return
        self._log("Portal: baixando o navegador do robô...")

        def _baixar() -> None:
            try:
                for nome in faltando:
                    navegador.instalar(
                        nome, lambda mensagem: self.fila.put(("log", mensagem))
                    )
                self.fila.put(("log", "Navegador do portal pronto para uso."))
            except Exception as erro:
                self.fila.put(("log", f"ERRO: {erro}"))

        threading.Thread(target=_baixar, daemon=True).start()

    def _cartao(
        self,
        pai: tk.Widget,
        titulo: str = "",
        legenda: str = "",
        expande: bool = False,
    ) -> tk.Frame:
        borda = Quadro(pai, bg=BORDA)
        borda.pack(fill="both" if expande else "x", expand=expande, pady=(0, 6))
        miolo = Quadro(borda, bg=CARTAO)
        miolo.pack(fill="both", expand=True, padx=1, pady=1)
        if titulo:
            cabecalho = Quadro(miolo, bg=CARTAO)
            cabecalho.pack(fill="x", padx=12, pady=(7, 5))
            Rotulo(
                cabecalho,
                text=titulo,
                bg=CARTAO,
                fg=TEXTO,
                font=(self.fonte, 9, "bold"),
            ).pack(side="left")
            if legenda:
                Rotulo(
                    cabecalho,
                    text=legenda,
                    bg=CARTAO,
                    fg=TEXTO_SUAVE,
                    font=(self.fonte, 8),
                ).pack(side="right")
            Quadro(miolo, bg="#E7E8E9", height=1).pack(fill="x")
        conteudo = Quadro(miolo, bg=CARTAO)
        conteudo.pack(fill="both", expand=True, padx=12, pady=(6, 7))
        return conteudo

    def _campo(
        self,
        pai: tk.Widget,
        coluna: int,
        legenda: str,
        variavel: tk.StringVar,
        largura: int,
    ) -> ttk.Entry:
        caixa = Quadro(pai, bg=CARTAO)
        caixa.grid(row=0, column=coluna, sticky="w", padx=(0, 22))
        ttk.Label(caixa, text=legenda, style="Legenda.TLabel").pack(anchor="w")
        entrada = ttk.Entry(
            caixa,
            textvariable=variavel,
            width=largura,
            style="Leitura.TEntry",
            state="readonly",
        )
        entrada.pack(anchor="w", pady=(3, 0))
        return entrada

    def _pintar_status(self) -> None:
        texto = self.var_status.get()
        baixo = texto.lower()
        if any(
            palavra in baixo
            for palavra in (
                "divergen",
                "não pague",
                "reprovad",
                "falha",
                "erro",
                "rejeit",
                "invalid",
            )
        ):
            cor = PERIGO
        elif any(
            palavra in baixo
            for palavra in (
                "aguard",
                "indispon",
                "recebido",
                "processando",
                "consultando",
                "pendênc",
                "pendenc",
            )
        ):
            cor = ALERTA
        elif "conclu" in baixo:
            cor = SUCESSO
        else:
            cor = TEXTO_SUAVE
        self.lbl_status.configure(text=f"●  {texto}", fg=cor)

    # ------------------------------------------------------------------
    # contexto (configuração e certificado)
    # ------------------------------------------------------------------

    def _completar_regras(self, caminho: Path | None) -> None:
        """Acrescenta ao regras_uf.json do usuário as UFs que vieram no pacote.

        As regras do usuário são preservadas; só entram UFs que ainda não
        existem no arquivo dele. UFs com ``revisao`` mais nova no pacote são
        substituídas (correções de regra, como o documento de origem do RJ).
        """
        if caminho is None:
            return
        caminho = Path(caminho)
        padrao = RECURSOS / "regras_uf.json"
        if not caminho.exists() or not padrao.exists():
            return
        if caminho.resolve() == padrao.resolve():
            return
        try:
            atuais = json.loads(caminho.read_text(encoding="utf-8"))
            novos = json.loads(padrao.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        faltando = {uf: regra for uf, regra in novos.items() if uf not in atuais}
        corrigidas: dict[str, dict] = {}
        for uf, regra in novos.items():
            if uf in faltando:
                continue
            try:
                revisao_nova = int(regra.get("revisao") or 0)
                revisao_atual = int((atuais.get(uf) or {}).get("revisao") or 0)
            except (TypeError, ValueError):
                continue
            if revisao_nova > revisao_atual:
                corrigidas[uf] = regra
        if not faltando and not corrigidas:
            return
        atuais.update(faltando)
        atuais.update(corrigidas)
        temporario = caminho.with_suffix(".tmp")
        try:
            temporario.write_text(
                json.dumps(atuais, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            os.replace(temporario, caminho)
        except OSError:
            try:
                temporario.unlink()
            except OSError:
                pass
            return
        if faltando:
            self._log("Regras locais atualizadas: " + ", ".join(sorted(faltando)))
        if corrigidas:
            self._log(
                "Regras locais corrigidas: " + ", ".join(sorted(corrigidas))
            )

    def _carregar_contexto(self) -> None:
        try:
            self.config = carregar_config(CONFIG_PATH, tolerar_sem_senha=True)
        except Exception as erro:
            self.config = None
            self._log(f"ERRO na configuração: {erro}")
            self.lbl_certificado.configure(
                text="Configuração inválida (config.json)", fg=PERIGO
            )
            self.lbl_cert_ponto.configure(fg=PERIGO)
            self._bloquear("Corrija o config.json ou atualize o certificado.")
            return
        self._completar_regras(self.config.arquivo_regras)
        if self.config.schemas_dir is not None and not Path(
            self.config.schemas_dir
        ).is_dir():
            # No EXE os schemas viajam dentro do pacote (sys._MEIPASS).
            embutidos = RECURSOS / "schemas_gnre"
            if embutidos.is_dir():
                self.config.schemas_dir = embutidos

        self.var_ambiente.set(self.config.ambiente)
        try:
            self.certificado = carregar_certificado(self.config.caminho_pfx, self.config.senha)
        except Exception as erro:
            self.certificado = None
            self._log(f"ERRO no certificado: {erro}")
            self.lbl_certificado.configure(
                text="Não foi possível carregar o certificado "
                "(use 'Certificado digital')",
                fg=PERIGO,
            )
            self.lbl_cert_ponto.configure(fg=PERIGO)
            self._bloquear("Atualize o certificado para começar.")
            return

        cert = self.certificado
        texto = (
            f"{cert.razao_social}\n"
            f"CNPJ {cert.cnpj} · até {cert.validade:%d/%m/%Y}"
        )
        if cert.avisos:
            texto += "\nATENÇÃO: " + " ".join(cert.avisos)
            self.lbl_certificado.configure(text=texto, fg=ALERTA)
            self.lbl_cert_ponto.configure(fg=ALERTA)
        else:
            self.lbl_certificado.configure(text=texto, fg=TEXTO_SUAVE)
            self.lbl_cert_ponto.configure(fg=SUCESSO)
        for aviso in cert.avisos:
            self._log(f"AVISO: {aviso}")
        if not self.em_execucao:
            self.btn_emitir.configure(state="normal")
        self.var_status.set("Pronto. Informe o número do CT-e, o XML ou o PDF.")

    def _atualizar_certificado(self) -> None:
        DialogoCertificado(self.root, self)

    def _configurar_edocs(self) -> None:
        DialogoEdocs(self.root, self)

    def _bloquear(self, motivo: str) -> None:
        self.btn_emitir.configure(state="disabled")
        self.var_status.set(motivo)

    # ------------------------------------------------------------------
    # ações
    # ------------------------------------------------------------------

    def _caminhos_selecionados(self) -> list[str]:
        if self.modo_entrada == "numero":
            return [
                item["caminho"]
                for item in self.chaves
                if item.get("caminho") and not item.get("erro")
            ]
        if len(self.arquivos) > 1:
            return list(self.arquivos)
        caminho = self.var_arquivo.get().strip().strip('"')
        return [caminho] if caminho else []

    def _limpar_leitura(self) -> None:
        self.arquivos_lidos = {}
        self.dados = None
        self.arquivo_lido = None
        self.resultado = None
        self.pdf_path = None
        self.var_cte.set("")
        self.var_uf.set("")
        self.var_valor.set("")
        self.var_vencimento.set(vencimento_padrao().strftime("%d/%m/%Y"))
        self.var_pagamento.set(date.today().strftime("%d/%m/%Y"))
        self.entrada_uf.configure(state="readonly")

    def _trocar_aba(self, modo: str) -> None:
        if modo == self.modo_entrada:
            self._focar_cte()
            return
        self.modo_entrada = modo
        for painel in (self.painel_numero, self.painel_xml, self.painel_pdf):
            painel.pack_forget()
        for botao in (self.btn_aba_numero, self.btn_aba_xml, self.btn_aba_pdf):
            botao.configure(style="Aba.TButton")
        if modo == "numero":
            self.painel_numero.pack(fill="x")
            self.btn_aba_numero.configure(style="AbaAtiva.TButton")
            self.legenda_aba.configure(text="Informe o número do CT-e autorizado.")
            self.var_status.set(
                "Informe o número do CT-e. O XML é baixado no portal Edocs."
            )
        elif modo == "pdf":
            self.painel_pdf.pack(fill="x")
            self.btn_aba_pdf.configure(style="AbaAtiva.TButton")
            self.legenda_aba.configure(text="Selecione o DACTE em PDF.")
            self.var_status.set(
                "Selecione o PDF do DACTE: a chave do CT-e é lida do documento."
            )
        else:
            self.painel_xml.pack(fill="x")
            self.btn_aba_xml.configure(style="AbaAtiva.TButton")
            self.legenda_aba.configure(text="Selecione o XML autorizado.")
            self.var_status.set("Selecione o XML do CT-e.")
        self._limpar_leitura()
        self._focar_cte()

    @staticmethod
    def _formatar_chave(chave: str) -> str:
        return " ".join(chave[i : i + 4] for i in range(0, len(chave), 4))

    @staticmethod
    def _moeda(valor: float) -> str:
        texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"R$ {texto}"

    def _rotulo_valor(self, lidos: dict[str, DadosCTe]) -> str:
        valores = [dados.valor_icms for dados in lidos.values() if dados.valor_icms > 0]
        if not valores:
            return ""
        distintos = {round(valor, 2) for valor in valores}
        if len(distintos) == 1:
            texto = self._moeda(valores[0])
            return f"{texto} cada" if len(valores) > 1 else texto
        return f"{self._moeda(sum(valores))} total"

    def _resetar_selecao(self) -> None:
        self.entrada_arquivo.configure(state="normal")
        self.arquivos = []
        self.arquivos_lidos = {}
        self.dados = None
        self.arquivo_lido = None
        self.resultado = None
        self.pdf_path = None
        self.var_arquivo.set("")
        self.var_cte.set("")
        self.var_uf.set("")
        self.var_valor.set("")
        self.var_vencimento.set(vencimento_padrao().strftime("%d/%m/%Y"))
        self.var_pagamento.set(date.today().strftime("%d/%m/%Y"))
        self.entrada_uf.configure(state="readonly")
        self._atualizar_selecao()

    def _modo_varias(self) -> bool:
        return self.var_modo.get() == "varias"

    def _mudar_modo(self) -> None:
        self._limpar_leitura()
        self._ajustar_lista_chaves()
        if self.modo_entrada == "numero":
            if self._modo_varias():
                self.var_status.set(
                    "Modo várias GNRE: adicione os números dos CT-es do mesmo estado."
                )
            else:
                self.var_status.set("Modo GNRE única: informe o número do CT-e.")
        elif self.modo_entrada == "pdf":
            self.var_status.set("Selecione o PDF do DACTE do CT-e.")
        elif self._modo_varias():
            self.var_status.set("Modo várias GNRE: selecione XMLs do mesmo estado.")
        else:
            self.var_status.set("Modo GNRE única: selecione um XML do CT-e.")

    def _ajustar_lista_chaves(self) -> None:
        """A lista só aparece no modo várias; na GNRE única fica oculta."""
        if self._modo_varias():
            self.lista_chaves.configure(height=2)
            self.caixa_lista.pack(fill="x", pady=(5, 0))
            return
        self.caixa_lista.pack_forget()
        self.lista_chaves.configure(height=1)
        if len(self.chaves) <= 1:
            return
        ultima = self.chaves[-1]
        for chave in list(self.lista_chaves.get_children()):
            if chave != ultima["chave"]:
                self.lista_chaves.delete(chave)
        self.chaves = [ultima]
        self._limpar_leitura()
        self._log("Modo GNRE única: mantida apenas a última chave da lista.")

    def _atualizar_selecao(self) -> None:
        self.btn_emitir.configure(
            text="Emitir guias" if self._modo_varias() else "Emitir guia"
        )

    def _abrir_lote(self) -> None:
        self._trocar_aba("xml")
        self.var_modo.set("varias")
        self._procurar()

    # ------------------------------------------------------------------
    # entrada por número (ou chave) do CT-e
    # ------------------------------------------------------------------

    def _item_chave(self, chave: str) -> dict | None:
        return next((item for item in self.chaves if item["chave"] == chave), None)

    @staticmethod
    def _rotulo_chave(chave: str) -> str:
        try:
            numero, serie = numero_e_serie_da_chave(chave)
        except Exception:
            return chave
        if not numero:
            return chave
        return f"CT-e nº {numero} · série {serie}"

    @staticmethod
    def _rotulo_cte(dados: DadosCTe) -> str:
        if not dados.serie:
            return str(dados.numero)
        return f"{dados.numero} · série {dados.serie}"

    def _linha_chave(self, item: dict) -> None:
        if not self.lista_chaves.exists(item["chave"]):
            return
        self.lista_chaves.item(
            item["chave"],
            values=(self._rotulo_chave(item["chave"]), item["situacao"]),
            tags=(item["tag"],),
        )

    def _definir_situacao(self, chave: str, situacao: str, tag: str) -> None:
        item = self._item_chave(chave)
        if item is None:
            return
        item["situacao"] = situacao
        item["tag"] = tag
        self._linha_chave(item)

    def _adicionar_numero(self) -> None:
        """Aceita só o número do CT-e (até 9 dígitos) ou a chave completa."""
        texto = re.sub(r"\D", "", self.var_chave.get())
        if not texto:
            return
        self.var_chave.set("")
        if len(texto) == 44:
            self._entrada_por_chave(texto)
            return
        if len(texto) > 9:
            messagebox.showwarning(
                "Número inválido",
                "Informe apenas o número do CT-e (até 9 dígitos). Se preferir, "
                "cole a chave completa com 44 dígitos.",
            )
            self.var_status.set(
                "Número inválido: use só o número do CT-e ou a chave de 44 dígitos."
            )
            return
        self._buscar_numero(texto)

    def _entrada_por_chave(self, chave: str) -> None:
        try:
            validar_chave(chave)
        except Exception as erro:
            messagebox.showwarning("Chave inválida", str(erro))
            self.var_status.set("Chave inválida. Confira os 44 dígitos.")
            return
        if self._item_chave(chave) is not None:
            messagebox.showinfo("CT-e repetido", "Este CT-e já está na lista.")
            return
        if self.modo_entrada != "numero":
            self._trocar_aba("numero")
        if not self._modo_varias() and self.chaves:
            for antiga in list(self.lista_chaves.get_children()):
                self.lista_chaves.delete(antiga)
            self.chaves = []
            self._limpar_leitura()
            self._log("Modo GNRE única: o CT-e anterior foi substituído.")
        item = {
            "chave": chave,
            "situacao": "Aguardando o XML...",
            "tag": "pendente",
            "caminho": None,
            "erro": None,
            "ambiente": self.var_ambiente.get(),
        }
        self.chaves.append(item)
        self.lista_chaves.insert(
            "", "end", iid=chave,
            values=(self._rotulo_chave(chave), item["situacao"]),
            tags=("pendente",),
        )
        self.lista_chaves.see(chave)
        self._ajustar_lista_chaves()
        self._log(f"CT-e adicionado: {self._rotulo_chave(chave)}")
        self.var_status.set("Baixando o XML do CT-e...")
        self._fila_chaves.put(chave)

    def _buscar_numero(self, numero: str) -> None:
        """Entrada só com o número do CT-e: resolve no Edocs e baixa o XML."""
        numero = numero.lstrip("0") or "0"
        if carregar_conta(DADOS_DIR) is None:
            messagebox.showinfo(
                "Conta do portal Edocs",
                "Para buscar pelo número do CT-e, cadastre a conta do portal "
                "Edocs no menu → Conta do portal Edocs.",
            )
            self.var_status.set("Cadastre a conta do Edocs para buscar pelo número.")
            return
        if self.modo_entrada != "numero":
            self._trocar_aba("numero")
        self.var_status.set(f"Localizando o CT-e nº {numero} no Edocs...")
        self._log(f"Buscando o CT-e nº {numero} no portal Edocs...")
        self._fila_chaves.put(("numero", numero))

    def _resolver_numero(self, numero: str) -> None:
        conta = carregar_conta(DADOS_DIR)
        if conta is None:
            self.fila.put(
                (
                    "numero_erro",
                    (numero, "A conta do portal Edocs não está cadastrada."),
                )
            )
            return
        try:
            with PortalEdocs(
                conta, log=lambda mensagem: self.fila.put(("log", mensagem))
            ) as portal:
                chave, caminho = portal.obter(numero, self.xml_dir)
        except Exception as erro:
            self.fila.put(("numero_erro", (numero, f"{erro}")))
            return
        self.fila.put(("numero_ok", (numero, chave, str(caminho))))

    def _chave_do_numero(self, numero: str, chave: str, caminho: str) -> None:
        if self._item_chave(chave) is None:
            if not self._modo_varias() and self.chaves:
                for antiga in list(self.lista_chaves.get_children()):
                    self.lista_chaves.delete(antiga)
                self.chaves = []
                self._limpar_leitura()
            item = {
                "chave": chave,
                "situacao": "XML pronto",
                "tag": "pronto",
                "caminho": caminho,
                "erro": None,
                "ambiente": self.var_ambiente.get(),
            }
            self.chaves.append(item)
            self.lista_chaves.insert(
                "", "end", iid=chave,
                values=(self._rotulo_chave(chave), item["situacao"]),
                tags=("pronto",),
            )
            self.lista_chaves.see(chave)
            self._ajustar_lista_chaves()
            self._log(
                f"CT-e nº {numero} localizado no Edocs: "
                f"{self._formatar_chave(chave)}"
            )
        item = self._item_chave(chave)
        if item is not None:
            item["caminho"] = caminho
            item["erro"] = None
        self._definir_situacao(chave, "XML pronto", "pronto")
        self.var_status.set("CT-e localizado no Edocs. Lendo os dados da guia...")
        self._ler_cte(avisar=False)

    def _baixar_do_edocs(self, chave: str) -> str | None:
        conta = carregar_conta(DADOS_DIR)
        if conta is None:
            return None
        self.fila.put(
            (
                "log",
                "XML não está na distribuição da SEFAZ; procurando no portal Edocs...",
            )
        )
        try:
            with PortalEdocs(
                conta, log=lambda mensagem: self.fila.put(("log", mensagem))
            ) as portal:
                _, caminho = portal.obter_por_chave(chave, self.xml_dir)
        except Exception as erro:
            self.fila.put(("log", f"Edocs: {erro}"))
            return None
        return str(caminho)

    def _baixar_chaves(self) -> None:
        while True:
            pedido = self._fila_chaves.get()
            if pedido is None:
                return
            if isinstance(pedido, tuple):
                self._resolver_numero(pedido[1])
                continue
            chave = pedido
            item = self._item_chave(chave)
            if item is None:
                continue
            cert = self.certificado
            if cert is None:
                self.fila.put(
                    ("chave_erro", (chave, "Certificado digital não carregado."))
                )
                continue
            cache = self.xml_dir / f"{chave}.xml"
            if cache.exists() and time.monotonic() - self._ultima_distribuicao < 300:
                self.fila.put(("chave_pronta", (chave, str(cache))))
                continue
            self.fila.put(("chave_situacao", (chave, "Consultando a SEFAZ...")))
            config = self.config
            # O CT-e é documento de produção mesmo quando a GNRE é emitida em
            # homologação; a homologação só entra como segunda tentativa.
            ambientes = ["1"] + (["2"] if item["ambiente"] != "1" else [])
            caminho = None
            falhas: dict[str, str] = {}
            for ambiente in ambientes:
                if ambiente == "2":
                    self.fila.put(
                        ("log", "CT-e não está em produção; consultando a homologação.")
                    )
                try:
                    with DistribuicaoCTe(
                        cert,
                        self.xml_dir,
                        ambiente=ambiente,
                        uf_autor=config.uf_autor if config is not None else "42",
                        timeout=config.timeout if config is not None else 60,
                        verificar_ssl=config.verificar_ssl if config is not None else True,
                        log=lambda mensagem: self.fila.put(("log", mensagem)),
                    ) as cliente:
                        caminho = cliente.obter(chave)
                    break
                except Exception as erro:
                    falhas[ambiente] = f"{erro}"
            self._ultima_distribuicao = time.monotonic()
            if caminho is None:
                caminho = self._baixar_do_edocs(chave)
            if caminho is not None:
                self.fila.put(("chave_pronta", (chave, str(caminho))))
            else:
                mensagem = falhas.get("1") or next(iter(falhas.values()))
                self.fila.put(("chave_erro", (chave, mensagem)))

    def _remover_chave(self) -> None:
        selecao = self.lista_chaves.selection()
        if not selecao:
            messagebox.showwarning("Aviso", "Selecione o CT-e que deseja remover.")
            return
        chave = selecao[0]
        self.lista_chaves.delete(chave)
        self.chaves = [item for item in self.chaves if item["chave"] != chave]
        if self._caminhos_selecionados():
            self._ler_cte(avisar=False)
        else:
            self._limpar_leitura()
            self.var_status.set("Nenhum CT-e selecionado.")

    def _limpar_chaves(self) -> None:
        for chave in list(self.lista_chaves.get_children()):
            self.lista_chaves.delete(chave)
        self.chaves = []
        self._limpar_leitura()
        self.var_status.set("Lista de CT-es limpa.")

    @staticmethod
    def _chave_do_dacte(caminho: Path) -> str:
        """Lê a chave do CT-e impressa no DACTE (modelo 57)."""
        try:
            from pypdf import PdfReader
        except ImportError as erro:
            raise RuntimeError(
                "Leitura de PDF indisponível neste computador. "
                "Use a aba Número do CT-e."
            ) from erro
        try:
            leitor = PdfReader(str(caminho))
            texto = "\n".join(
                pagina.extract_text() or "" for pagina in leitor.pages[:3]
            )
        except Exception as erro:
            raise RuntimeError(f"PDF ilegível: {erro}") from erro

        candidatas: list[str] = []
        for bruto in re.findall(r"\d(?:[ -]?\d){43,79}", texto):
            digitos = re.sub(r"\D", "", bruto)
            for inicio in range(len(digitos) - 43):
                chave = digitos[inicio : inicio + 44]
                if chave[20:22] != "57" or chave in candidatas:
                    continue
                try:
                    validar_chave(chave)
                except Exception:
                    continue
                candidatas.append(chave)
        if candidatas:
            return candidatas[0]
        raise RuntimeError(
            "Não encontrei a chave do CT-e neste PDF. Confira se é o DACTE e, "
            "se o arquivo for digitalizado sem texto, use a aba Número do CT-e."
        )

    def _procurar_pdf(self) -> None:
        escolhido = filedialog.askopenfilename(
            title="Selecionar o DACTE em PDF",
            initialdir=self._pasta_dialogo("pasta_pdf") or None,
            filetypes=[("Arquivos PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if not escolhido:
            return
        self._lembrar_pasta("pasta_pdf", escolhido)
        self.var_pdf.set(escolhido)
        self._ler_pdf()

    def _ler_pdf(self) -> None:
        caminho = Path(self.var_pdf.get().strip().strip('"'))
        if not caminho.is_file():
            messagebox.showwarning("PDF", "Selecione o PDF do DACTE do CT-e.")
            return
        self.var_status.set("Lendo a chave do CT-e no PDF...")
        try:
            chave = self._chave_do_dacte(caminho)
        except Exception as erro:
            self.var_status.set("Não foi possível ler a chave no PDF.")
            self._log(f"ERRO no PDF {caminho.name}: {erro}")
            messagebox.showerror("PDF", f"{erro}")
            return
        self._log(f"PDF lido: {caminho.name} · {self._rotulo_chave(chave)}")
        if self.modo_entrada != "numero":
            self._trocar_aba("numero")
        self._entrada_por_chave(chave)

    def _procurar(self) -> None:
        inicial = self._pasta_dialogo("pasta_xml", DADOS_DIR / "xmls") or None
        if self._modo_varias():
            arquivos = filedialog.askopenfilenames(
                title="Selecionar XMLs do CT-e (mesmo estado)",
                initialdir=inicial,
                filetypes=[("Arquivos XML", "*.xml"), ("Todos os arquivos", "*.*")],
            )
        else:
            escolhido = filedialog.askopenfilename(
                title="Selecionar XML do CT-e",
                initialdir=inicial,
                filetypes=[("Arquivos XML", "*.xml"), ("Todos os arquivos", "*.*")],
            )
            arquivos = (escolhido,) if escolhido else ()
        if not arquivos:
            return
        self._lembrar_pasta("pasta_xml", arquivos[0])
        self._resetar_selecao()
        caminhos = [str(Path(arquivo).resolve()) for arquivo in arquivos]
        if len(caminhos) == 1:
            self.var_arquivo.set(caminhos[0])
            self._log(f"Arquivo selecionado: {caminhos[0]}")
            if self._modo_varias():
                self.var_status.set("Lendo o CT-e...")
                self._ler_cte()
            else:
                self.var_status.set("Clique em 'Ler e conferir'.")
            return

        self.arquivos = caminhos
        self.var_arquivo.set(f"{len(caminhos)} XMLs selecionados")
        self.entrada_arquivo.configure(state="readonly")
        self._log(f"{len(caminhos)} arquivos selecionados:")
        for caminho in caminhos:
            self._log(f"- {caminho}")
        self.var_status.set("Lendo os CT-es...")
        self._ler_cte()

    def _ler_cte(self, avisar: bool = True) -> None:
        caminhos = self._caminhos_selecionados()
        if not caminhos:
            if avisar:
                messagebox.showwarning(
                    "Aviso", "Selecione um arquivo XML de CT-e válido."
                )
            else:
                self.var_status.set("Aguardando o XML do CT-e.")
            return
        if self.config is None:
            if avisar:
                messagebox.showerror(
                    "Erro", "Configuração inválida. Corrija o config.json."
                )
            else:
                self.var_status.set("Configuração inválida. Corrija o config.json.")
            return

        for caminho in caminhos:
            if not Path(caminho).exists():
                self.var_status.set("Arquivo não encontrado.")
                if avisar:
                    messagebox.showwarning(
                        "Aviso", f"Arquivo não encontrado:\n{caminho}"
                    )
                else:
                    self._log(f"ERRO: arquivo não encontrado: {caminho}")
                return

        self.arquivos_lidos = {}
        self.dados = None
        self.arquivo_lido = None
        self.var_cte.set("")
        self.var_uf.set("")
        self.var_valor.set("")
        self._atualizar_selecao()

        lidos: dict[str, DadosCTe] = {}
        for caminho in caminhos:
            try:
                lidos[str(Path(caminho).resolve())] = ler_cte_xml(caminho)
            except Exception as erro:
                self.var_status.set("Erro ao ler o CT-e.")
                self._log(f"ERRO ao ler o CT-e {caminho}: {erro}")
                if avisar:
                    messagebox.showerror(
                        "Erro ao ler o CT-e",
                        f"{Path(caminho).name}\n\n{erro}",
                    )
                return

        lote = self._modo_varias() or len(lidos) > 1
        ufs = {dados.uf_favorecida for dados in lidos.values() if dados.uf_favorecida}
        sem_uf = [caminho for caminho, dados in lidos.items() if not dados.uf_favorecida]

        if len(ufs) > 1:
            lista = ", ".join(sorted(ufs))
            self.var_status.set(f"XMLs de UFs diferentes ({lista}) — lote não carregado.")
            self._log(f"ERRO: os XMLs do lote têm UFs diferentes: {lista}.")
            if avisar:
                messagebox.showerror(
                    "UFs diferentes",
                    f"Os XMLs selecionados são de UFs diferentes ({lista}).\n"
                    "Selecione apenas arquivos do mesmo estado para gerar o lote.",
                )
            return
        if lote and sem_uf:
            nomes = "\n".join(f"- {Path(caminho).name}" for caminho in sem_uf)
            self.var_status.set("XML sem UF favorecida — lote não carregado.")
            self._log("ERRO: o lote contém XML sem UF favorecida:")
            for caminho in sem_uf:
                self._log(f"- {Path(caminho).name}")
            if avisar:
                messagebox.showerror(
                    "UF não informada",
                    "Estes XMLs não trazem a UF favorecida (ICMSOutraUF):\n"
                    f"{nomes}\n\nO lote exige a UF definida em todos os arquivos. "
                    "Emita esses arquivos individualmente e informe a UF.",
                )
            return

        self.arquivos_lidos = lidos
        self.arquivo_lido, self.dados = next(iter(lidos.items()))
        uf_comum = next(iter(ufs), "")
        self.var_cte.set(
            f"{len(lidos)} CT-es" if lote else self._rotulo_cte(self.dados)
        )
        self.var_uf.set(uf_comum)
        self.var_valor.set(self._rotulo_valor(lidos))
        venc = vencimento_padrao(uf_comum or None)
        self.var_vencimento.set(venc.strftime("%d/%m/%Y"))
        self.var_pagamento.set(date.today().strftime("%d/%m/%Y"))
        if uf_comum:
            self.entrada_uf.configure(state="readonly")
        else:
            self.entrada_uf.configure(state="normal")
            self.entrada_uf.focus_set()

        self._log("")
        if lote:
            if len(lidos) > 1:
                self._log(f"=== Lote de {len(lidos)} CT-es lidos (UF {uf_comum}) ===")
            else:
                self._log(f"=== CT-e lido (UF {uf_comum}) — modo lote ===")
            for caminho, dados in lidos.items():
                valor = f"{dados.valor_icms:,.2f}".replace(",", "X")
                valor = valor.replace(".", ",").replace("X", ".")
                self._log(
                    f"- CT-e {dados.numero} (série {dados.serie}) | "
                    f"{Path(caminho).name} | R$ {valor} | "
                    f"{dados.uf_ini} -> {dados.uf_fim}"
                )
                for aviso in dados.avisos:
                    self._log(f"  AVISO: {aviso}")
            self._log("Cada XML gera uma guia separada; a conferência é individual.")
        else:
            self._log("=== CT-e lido ===")
            for linha in self.dados.resumo().splitlines():
                self._log(linha)
            for aviso in self.dados.avisos:
                self._log(f"AVISO: {aviso}")

        if (
            not lote
            and self.certificado is not None
            and self.config is not None
            and not (
                portal_guia is not None
                and portal_guia.usa_portal(self.dados.uf_favorecida)
            )
        ):
            try:
                contribuinte = resolver_contribuinte(self.dados, self.certificado, self.config)
                self._log(
                    f"Contribuinte: {contribuinte.nome} | CNPJ {contribuinte.cnpj} | "
                    "CNPJ + endereço (sem IE na UF favorecida)"
                )
            except Exception as erro:
                self._log(f"AVISO: {erro}")

        if not lote and not self.dados.uf_favorecida:
            self._log(
                "AVISO: este CT-e não trouxe ICMSOutraUF. "
                "O campo UF favorecida foi liberado para preenchimento manual."
            )

        self._atualizar_selecao()
        if lote:
            if len(lidos) > 1:
                self.var_status.set(
                    f"{len(lidos)} CT-es lidos. Uma guia será gerada para cada XML."
                )
            else:
                self.var_status.set("CT-e lido. O modo lote gera uma guia para o XML.")
        else:
            self.var_status.set("CT-e lido. Confira os dados e escolha a ação.")

    def _emitir(self) -> None:
        if self.em_execucao:
            return
        if self.modo_entrada == "numero":
            pendentes = [item for item in self.chaves if not item.get("caminho")]
            if pendentes:
                messagebox.showwarning(
                    "Aviso",
                    f"{len(pendentes)} CT-e(s) ainda sem XML. Aguarde o download "
                    "ou remova os CT-es com erro antes de emitir.",
                )
                return
        caminhos = self._caminhos_selecionados()
        if not caminhos:
            if self.modo_entrada == "numero":
                messagebox.showwarning(
                    "Aviso", "Informe ao menos um número de CT-e."
                )
            else:
                messagebox.showwarning("Aviso", "Selecione o XML do CT-e.")
            return
        if self.config is None:
            messagebox.showerror("Erro", "Configuração inválida. Corrija o config.json.")
            return
        if self._modo_varias() or len(caminhos) > 1:
            self._emitir_lote(caminhos)
            return

        caminho = caminhos[0]
        if not Path(caminho).exists():
            messagebox.showwarning("Aviso", "Selecione o XML do CT-e.")
            return
        lido = (
            self.dados is not None
            and self.arquivo_lido == str(Path(caminho).resolve())
        )
        if not lido:
            # A rota (portal x GNRE) sai da UF do XML, nunca do que está na tela.
            try:
                self.dados = ler_cte_xml(caminho)
                self.arquivo_lido = str(Path(caminho).resolve())
                lido = True
            except Exception as erro:
                self._log(
                    f"AVISO: o CT-e não pôde ser lido antes da emissão ({erro})."
                )
        uf: str | None = None
        if lido and not self.dados.uf_favorecida:
            uf = self.var_uf.get().strip().upper() or None
            if not uf:
                messagebox.showwarning(
                    "Aviso",
                    "Este CT-e não informa a UF favorecida (ICMSOutraUF).\n"
                    "Informe a UF no campo 'UF favorecida'.",
                )
                return
        elif lido:
            self.var_uf.set(self.dados.uf_favorecida)
            self.var_cte.set(self._rotulo_cte(self.dados))

        uf_efetiva = (self.dados.uf_favorecida if lido else None) or uf
        via_portal = bool(portal_guia and portal_guia.usa_portal(uf_efetiva))
        if self.certificado is None and not via_portal:
            messagebox.showerror(
                "Erro",
                "Certificado digital inválido. Carregue o A1 para emitir pela GNRE.",
            )
            return

        vencimento: str | None = None
        if lido or uf:
            uf_calendario = (self.dados.uf_favorecida if lido else None) or uf
            venc = vencimento_padrao(uf_calendario)
            vencimento = venc.isoformat()
            self.var_vencimento.set(venc.strftime("%d/%m/%Y"))
        hoje = date.today()
        pagamento = hoje.isoformat()
        self.var_pagamento.set(hoje.strftime("%d/%m/%Y"))
        ambiente = self.var_ambiente.get()

        if ambiente == "1":
            if not messagebox.askyesno(
                "Emitir em produção",
                "A guia será emitida de verdade em PRODUÇÃO e gerará um débito fiscal.\n\n"
                "Confirma a emissão?",
            ):
                return

        self.em_execucao = True
        self.resultado = None
        self.pdf_path = None
        self._pdf_retry_id += 1
        self._monitor_recibo = ""
        self.btn_emitir.configure(state="disabled")
        self._limpar_log()
        self.var_status.set("Emitindo guia...")

        self._log(
            f"CT-e: {caminho}\n"
            f"UF favorecida: {uf_efetiva or 'automática'} | "
            f"Via: {'portal estadual (SP/ES/PR)' if via_portal else 'GNRE'} | Ambiente: "
            f"{'produção' if ambiente == '1' else 'homologação'}"
        )

        thread = threading.Thread(
            target=self._executar,
            args=(
                caminho,
                True,
                uf_efetiva or None,
                vencimento or None,
                pagamento or None,
                ambiente,
            ),
            daemon=True,
        )
        thread.start()

    @staticmethod
    def _falha_por_certificado(resultado: ResultadoEmissao | None) -> bool:
        """Só o 603 é do certificado; 404/403 são do portal e não trocam certificado."""
        if resultado is None or resultado.sucesso or resultado.guia_divergente:
            return False
        if resultado.pdf_path or resultado.uf_indisponivel:
            return False
        texto = " ".join(resultado.mensagens)
        return (
            "(603" in texto
            or "erro 603" in texto
            or "guia emitida por outro certificado" in texto
        )

    def _emitir_guia_rotativo(
        self,
        caminho: str,
        *,
        ambiente: str,
        emitir: bool,
        uf: str | None,
        vencimento: str | None,
        pagamento: str | None,
        certificado=None,
        cliente=None,
        ao_receber=None,
    ) -> ResultadoEmissao:
        """Emite e, se o portal recusar pelo certificado, percorre os demais guardados.

        Cada troca envia um lote novo (o portal cria outro recibo); se o recibo
        já tiver guia no outro certificado, a tentativa só consulta e imprime,
        sem gerar guia em duplicidade. Antes de qualquer envio, o histórico do
        app é conferido: CT-e com guia registrada nunca volta ao WS.
        """
        registrar = lambda mensagem: self.fila.put(("log", mensagem))

        # Trava de duplicidade: o portal deduplica por CT-e, então reenviar um
        # CT-e que já tem guia (inclusive emitida pelo site) devolve o mesmo
        # recibo em 404 para sempre. Aqui a guia existente é entregue direto.
        try:
            dados_hist = ler_cte_xml(caminho)
        except Exception:
            dados_hist = None
        if dados_hist is not None and self._site_em_curso_ativo(
            str(dados_hist.chave or "")
        ):
            registrar(
                f"AVISO: o robô do site está emitindo o CT-e {dados_hist.numero} "
                "agora; aguarde a entrega do PDF — nada foi reenviado."
            )
            em_curso = ResultadoEmissao(
                sucesso=False, ambiente=ambiente, dados=dados_hist
            )
            em_curso.falha_origem = "portal"
            em_curso.mensagens.append(
                "O site do GNRE está emitindo este CT-e neste momento; nenhum lote "
                "novo foi enviado. Aguarde o PDF (a guia já vai ser emitida lá); "
                "se demorar, confira no portal antes de emitir de novo."
            )
            setattr(em_curso, "_site_tentado", True)
            return em_curso
        if dados_hist is not None and dados_hist.chave:
            try:
                item = self._item_do_indice(dados_hist.chave, tolerante=False)
            except ErroIndiceCorrompido as erro:
                registrar(f"ERRO: {erro}")
                bloqueado = ResultadoEmissao(
                    sucesso=False, ambiente=ambiente, dados=dados_hist
                )
                bloqueado.falha_origem = "dados"
                bloqueado.mensagens.append(str(erro))
                setattr(bloqueado, "_site_tentado", True)
                return bloqueado
            if item is not None:
                pdf = item.get("pdf")
                if pdf and Path(str(pdf)).exists():
                    registrar(
                        f">>> CT-e {dados_hist.numero} já tem guia registrada "
                        f"({Path(str(pdf)).name}); entregando o PDF existente sem "
                        "enviar lote nenhum."
                    )
                    pronto = ResultadoEmissao(
                        sucesso=True,
                        ambiente=str(item.get("ambiente") or ambiente),
                        dados=dados_hist,
                    )
                    pronto.pdf_path = Path(str(pdf))
                    pronto.pdf_local = False
                    pronto.numero_controle = str(item.get("numero_controle") or "")
                    pronto.linha_digitavel = str(item.get("linha_digitavel") or "")
                    pronto.avisos.append(
                        "Guia já registrada no histórico; nenhum lote foi reenviado."
                    )
                    return pronto
                registrar(
                    "AVISO: este CT-e já consta como emitido no histórico "
                    f"(guia {item.get('numero_controle') or 'sem nº'}) e não há PDF "
                    "local; não vou emitir outra guia. Confira a guia no portal GNRE."
                )
                bloqueado = ResultadoEmissao(
                    sucesso=False, ambiente=ambiente, dados=dados_hist
                )
                bloqueado.falha_origem = "dados"
                bloqueado.mensagens.append(
                    "CT-e já emitido (histórico do app). Para não duplicar o "
                    "débito, nenhum lote foi enviado. Consulte a guia no portal GNRE."
                )
                setattr(bloqueado, "_site_tentado", True)
                return bloqueado

        # Pré-voo: confere a UF no portal e escolhe o certificado do CNPJ
        # emitente antes de enviar qualquer lote.
        if emitir and dados_hist is not None:
            uf_pre_voo = (
                uf or (dados_hist.uf_favorecida or "")
            ).strip().upper()
            if ambiente == "1" and uf_pre_voo:
                estado = self._uf_diagnostico_valor(uf_pre_voo)
                if estado is not None:
                    comunicacao, requisicao = estado
                    if comunicacao in {"I", "M"} or requisicao == "I":
                        registrar(
                            f"AVISO: a UF {uf_pre_voo} está indisponível no portal "
                            f"(comunicação {comunicacao or '?'}, requisição "
                            f"{requisicao or '?'}); nada foi enviado ao WS."
                        )
                        bloqueado = ResultadoEmissao(
                            sucesso=False, ambiente=ambiente, dados=dados_hist
                        )
                        bloqueado.falha_origem = "portal"
                        bloqueado.uf_indisponivel = True
                        bloqueado.mensagens.append(
                            f"A UF {uf_pre_voo} está indisponível no GNRE agora "
                            f"(comunicação {comunicacao or '?'}, requisição "
                            f"{requisicao or '?'}). Nenhum lote foi enviado e o "
                            "robô não foi acionado; tente de novo quando a UF voltar."
                        )
                        setattr(bloqueado, "_site_tentado", True)
                        return bloqueado
                    registrar(
                        f"Pré-voo: UF {uf_pre_voo} ok no portal (comunicação "
                        f"{comunicacao or '?'}, requisição {requisicao or '?'})."
                    )

        # Escolha do certificado pela resposta, não por quem emitiu o CT-e:
        # os dois certificados saem juntos na consulta da UF e emite o que
        # responder primeiro (a rotação continua como rede de segurança).
        if emitir and certificado is None and cliente is None:
            uf_corrida = uf or (
                dados_hist.uf_favorecida if dados_hist is not None else None
            )
            uf_corrida = (uf_corrida or "").strip().upper()
            if uf_corrida:
                escolhido = self._certificado_mais_rapido(
                    uf_corrida, ambiente, registrar
                )
                if escolhido is not None:
                    certificado = escolhido

        def tentar(cert=None, cli=None) -> ResultadoEmissao:
            return emitir_guia(
                caminho,
                config=self.config,
                ambiente=ambiente,
                emitir=emitir,
                gerar_pdf=True,
                consultar_regras=True,
                uf_favorecida=uf,
                data_vencimento=vencimento,
                data_pagamento=pagamento,
                aguardar_segundos=30,
                log=registrar,
                ao_receber=ao_receber,
                cert=cert,
                cliente=cli,
                entregar_ao_painel=bool(emitir),
            )

        resultado = None
        erro_rotacao: Exception | None = None
        try:
            resultado = tentar(certificado, cliente)
        except Exception as erro:
            texto_erro = str(erro)
            # Lote preso em 404 (outro certificado cria recibo novo) ou CNPJ
            # não habilitado na UF (102): o outro certificado pode resolver.
            if "mantém o lote" not in texto_erro and "(102" not in texto_erro:
                raise
            erro_rotacao = erro
        if resultado is not None and not self._falha_por_certificado(resultado):
            return resultado
        guardados = certificados_guardados(CONFIG_PATH)
        if len(guardados) < 2:
            if erro_rotacao is not None:
                raise erro_rotacao
            return resultado
        # A rotação não repete o certificado da primeira tentativa (que pode
        # ter vencido a corrida sem ser o ativo do app).
        indice_tentado = getattr(certificado, "_gnre_indice", None)
        if indice_tentado is not None:
            tentados = {indice_tentado}
        else:
            tentados = {item["indice"] for item in guardados if item["ativo"]}
        for item in guardados:
            if item["indice"] in tentados:
                continue
            tentados.add(item["indice"])
            try:
                novo = carregar_certificado(
                    item["pfx_path"], senha_guardada(CONFIG_PATH, item["indice"])
                )
            except Exception as erro:
                registrar(
                    f"AVISO: certificado {item['nome']} indisponível para a troca ({erro})."
                )
                continue
            if erro_rotacao is not None and "(102" in str(erro_rotacao):
                registrar(
                    "Este CNPJ não está habilitado no WebService para a UF "
                    f"(102); tentando o certificado {item['nome']} "
                    f"(CNPJ {novo.cnpj})."
                )
            elif erro_rotacao is not None:
                registrar(
                    "O portal mantém este lote em 404 mesmo após o reenvio; "
                    f"tentando o certificado {item['nome']} (CNPJ {novo.cnpj}) para "
                    "criar um recibo novo. Se a guia já existir, ela só será "
                    "consultada, sem duplicidade."
                )
            else:
                registrar(
                    "O recibo pertence a outro certificado (603 — é do certificado, "
                    f"não do portal). Tentando o certificado {item['nome']} "
                    f"(CNPJ {novo.cnpj}). Se o recibo já tiver guia nesse certificado, "
                    "ela só é consultada e impressa, sem guia em duplicidade."
                )
            try:
                resultado = tentar(novo, None)
            except Exception as erro:
                texto_erro = str(erro)
                if "mantém o lote" in texto_erro or "(102" in texto_erro:
                    erro_rotacao = erro
                    continue
                raise
            if not self._falha_por_certificado(resultado):
                if resultado.sucesso:
                    registrar(
                        f"Emissão concluída com o certificado {item['nome']}. "
                        "Defina-o como ativo em 'Certificado digital' para usá-lo primeiro."
                    )
                return resultado
        if erro_rotacao is not None:
            raise erro_rotacao
        return resultado

    def _executar(
        self,
        caminho: str,
        emitir: bool,
        uf: str | None,
        vencimento: str | None,
        pagamento: str | None,
        ambiente: str,
    ) -> None:
        inicio = time.monotonic()
        try:
            dados = self.dados
            if dados is None or self.arquivo_lido != str(Path(caminho).resolve()):
                try:
                    dados = ler_cte_xml(caminho)
                except Exception:
                    dados = self.dados
            uf_efetiva = (dados.uf_favorecida if dados is not None else None) or uf
            if portal_guia is not None and portal_guia.usa_portal(uf_efetiva):
                resultado = portal_guia.emitir(
                    caminho,
                    dados=dados,
                    log=lambda mensagem: self.fila.put(("log", mensagem)),
                    visivel=self._portal_visivel,
                )
            elif (uf_efetiva or "").strip().upper() in ("SP", "ES", "PR"):
                raise RuntimeError(
                    f"A UF {uf_efetiva} só pode ser emitida pelo portal e o robô "
                    "do portal não carregou nesta execução. Nada foi enviado à GNRE."
                )
            else:
                try:
                    resultado = self._emitir_guia_rotativo(
                        caminho,
                        ambiente=ambiente,
                        emitir=emitir,
                        uf=uf,
                        vencimento=vencimento,
                        pagamento=pagamento,
                        ao_receber=lambda recibo: self.fila.put(("recibo", recibo)),
                    )
                except Exception as erro:
                    texto_erro = str(erro)
                    if any(
                        marca in texto_erro
                        for marca in (
                            "429",
                            "limitou as requisições",
                            "fora do ar",
                            "Falha de comunicação",
                        )
                    ):
                        # Portal sobrecarregado ou sem resposta: o lote pode ter
                        # sido aceito; o site agora duplicaria (caso 4467).
                        raise
                    if ambiente != "1" or not emitir or portal_guia is None:
                        raise
                    # WS fora do ar (certificado/rede): o site nacional resolve agora.
                    site = self._emitir_pelo_site(caminho, dados)
                    if site is None or not site.sucesso or not site.pdf_path:
                        raise
                    resultado = site
                else:
                    if ambiente == "1" and emitir:
                        resultado = self._tentar_site_em_falha(
                            caminho, dados, resultado
                        )
        except Exception as erro:
            self.fila.put(("erro", f"{type(erro).__name__}: {erro}"))
        else:
            setattr(resultado, "_inicio_emissao", inicio)
            self.fila.put(("fim", resultado))

    def _emitir_lote(self, caminhos: list[str]) -> None:
        faltando = [caminho for caminho in caminhos if caminho not in self.arquivos_lidos]
        if faltando:
            dica = (
                "Aguarde o download dos XMLs dos CT-es antes de emitir."
                if self.modo_entrada == "numero"
                else "Clique em 'Ler e conferir' para validar o lote antes de emitir."
            )
            messagebox.showinfo("Leia os CT-es", dica)
            return
        dados = [self.arquivos_lidos[caminho] for caminho in caminhos]
        ufs = {item.uf_favorecida for item in dados}
        if len(ufs) != 1 or not next(iter(ufs)):
            messagebox.showerror(
                "UFs diferentes",
                "O lote precisa de XMLs do mesmo estado, todos com UF definida.",
            )
            return
        uf = next(iter(ufs))
        venc = vencimento_padrao(uf)
        hoje = date.today()
        self.var_cte.set(f"{len(caminhos)} CT-es")
        self.var_uf.set(uf)
        self.var_vencimento.set(venc.strftime("%d/%m/%Y"))
        self.var_pagamento.set(hoje.strftime("%d/%m/%Y"))
        ambiente = self.var_ambiente.get()
        total_guias = len(caminhos)
        plural = "s" if total_guias > 1 else ""

        if ambiente == "1":
            if not messagebox.askyesno(
                "Emitir lote em produção",
                f"{total_guias} guia{plural} {'serão emitidas' if plural else 'será emitida'} "
                "de verdade em PRODUÇÃO e gerará débitos fiscais.\n\nConfirma a emissão?",
            ):
                return

        self.em_execucao = True
        self.resultado = None
        self.pdf_path = None
        self._pdf_retry_id += 1
        self._monitor_recibo = ""
        self.btn_emitir.configure(state="disabled")
        self._limpar_log()
        self.var_status.set(
            f"Emitindo {total_guias} guia{plural}..."
        )
        self._log(
            f"Lote: {total_guias} CT-e{plural} | UF {uf} | Ambiente "
            f"{'produção' if ambiente == '1' else 'homologação'}\n"
            "Ao final da emissão você escolhe onde salvar os PDFs."
        )

        thread = threading.Thread(
            target=self._executar_lote,
            args=(
                caminhos,
                dict(self.arquivos_lidos),
                uf,
                venc.isoformat(),
                hoje.isoformat(),
                ambiente,
            ),
            daemon=True,
        )
        thread.start()

    def _executar_lote(
        self,
        caminhos: list[str],
        lidos: dict[str, DadosCTe],
        uf: str,
        vencimento: str,
        pagamento: str,
        ambiente: str,
    ) -> None:
        total = len(caminhos)
        resumo: list[dict] = []
        via_portal = portal_guia is not None and portal_guia.usa_portal(uf)
        try:
            if via_portal:
                for indice, caminho in enumerate(caminhos, 1):
                    item = self._item_do_lote(indice, caminho, lidos)
                    self.fila.put(("log", ""))
                    self.fila.put(
                        ("log", f"=== CT-e {indice}/{total}: {Path(caminho).name} ===")
                    )
                    self.fila.put(("lote_etapa", (indice, total)))
                    try:
                        resultado = portal_guia.emitir(
                            caminho,
                            dados=lidos.get(caminho),
                            log=lambda mensagem: self.fila.put(("log", mensagem)),
                            visivel=self._portal_visivel,
                        )
                        item["resultado"] = resultado
                        self._classificar_item(item, resultado)
                    except Exception as erro:
                        item["tipo"] = "falha"
                        item["mensagem"] = f"{type(erro).__name__}: {erro}"
                        self.fila.put(("log", f"ERRO: {item['mensagem']}"))
                    resumo.append(item)
                return
            registrar_lote = lambda mensagem: self.fila.put(("log", mensagem))
            certificado = self._certificado_mais_rapido(
                uf, ambiente, registrar_lote
            )
            if certificado is None:
                try:
                    certificado = carregar_certificado(
                        self.config.caminho_pfx, self.config.senha
                    )
                except Exception as erro:
                    mensagem = f"{type(erro).__name__}: {erro}"
                    self.fila.put(("log", f"ERRO: {mensagem}"))
                    for indice, caminho in enumerate(caminhos, 1):
                        item = self._item_do_lote(indice, caminho, lidos)
                        item["mensagem"] = mensagem
                        resumo.append(item)
                    return
            for aviso in certificado.avisos:
                self.fila.put(("log", f"AVISO: {aviso}"))
            # Um único cliente para o lote inteiro: o certificado é carregado
            # uma vez e o TLS fica aquecido entre um CT-e e outro.
            with ClienteGNRE(
                certificado,
                ambiente=ambiente,
                timeout=self.config.timeout,
                verificar_ssl=self.config.verificar_ssl,
                log=lambda mensagem: self.fila.put(("log", mensagem)),
            ) as cliente:
                for indice, caminho in enumerate(caminhos, 1):
                    item = self._item_do_lote(indice, caminho, lidos)
                    self.fila.put(("log", ""))
                    self.fila.put(
                        ("log", f"=== CT-e {indice}/{total}: {Path(caminho).name} ===")
                    )
                    self.fila.put(("lote_etapa", (indice, total)))
                    inicio_item = time.monotonic()
                    try:
                        resultado = self._emitir_guia_rotativo(
                            caminho,
                            ambiente=ambiente,
                            emitir=True,
                            uf=uf,
                            vencimento=vencimento,
                            pagamento=pagamento,
                            certificado=certificado,
                            cliente=cliente,
                            ao_receber=lambda recibo, i=indice: self.fila.put(
                                ("recibo_lote", (i, total, recibo))
                            ),
                        )
                        if ambiente == "1":
                            resultado = self._tentar_site_em_falha(
                                caminho, lidos.get(caminho), resultado
                            )
                        setattr(resultado, "_inicio_emissao", inicio_item)
                        item["resultado"] = resultado
                        self._classificar_item(item, resultado)
                    except Exception as erro:
                        item["tipo"] = "falha"
                        item["mensagem"] = f"{type(erro).__name__}: {erro}"
                        self.fila.put(("log", f"ERRO: {item['mensagem']}"))
                    resumo.append(item)
        finally:
            self.fila.put(("lote_fim", resumo))

    def _item_do_lote(
        self, indice: int, caminho: str, lidos: dict[str, DadosCTe]
    ) -> dict:
        dados = lidos.get(caminho)
        return {
            "indice": indice,
            "caminho": caminho,
            "numero": (dados.numero if dados else "") or Path(caminho).stem,
            "tipo": "falha",
            "resultado": None,
            "destino": None,
            "mensagem": "",
        }

    def _classificar_item(self, item: dict, resultado: ResultadoEmissao) -> None:
        if resultado.guia_divergente:
            item["tipo"] = "divergente"
            item["mensagem"] = "; ".join(resultado.divergencias)
            self.fila.put(
                ("log", "ERRO: guia divergente — NÃO PAGUE. Nenhum PDF foi gerado.")
            )
            return
        if resultado.pdf_path:
            item["tipo"] = "ok"
            item["pdf_origem"] = str(resultado.pdf_path)
            self.fila.put(
                ("log", f"Guia {item['numero']} emitida; PDF pronto para salvar.")
            )
            return
        guias = self._guias_processadas(resultado)
        if guias:
            item["tipo"] = "sem_pdf"
            item["mensagem"] = self._detalhe_guias(guias).replace("\n", " | ")
            self.fila.put(
                (
                    "log",
                    f"AVISO: guia {item['numero']} emitida sem PDF do portal; "
                    "pague pela linha digitável.",
                )
            )
            return
        if resultado.uf_indisponivel:
            item["tipo"] = "uf"
            item["mensagem"] = " ".join(resultado.mensagens) or "UF indisponível."
            self.fila.put(("log", f"ERRO: guia {item['numero']} — UF indisponível."))
            return
        if resultado.numero_recibo:
            concluido = str((resultado.situacao or {}).get("codigo") or "") in {"402", "403"}
            if concluido:
                item["tipo"] = "falha"
                item["mensagem"] = (
                    " ".join(resultado.mensagens) or "Guia rejeitada pelo portal."
                )
                self.fila.put(
                    (
                        "log",
                        f"ERRO: guia {item['numero']} não emitida — rejeitada pelo "
                        f"portal (recibo {resultado.numero_recibo}).",
                    )
                )
                return
            item["tipo"] = "pendente"
            item["mensagem"] = f"recibo {resultado.numero_recibo}"
            self.fila.put(
                (
                    "log",
                    f"AVISO: guia {item['numero']} ainda em processamento "
                    f"(recibo {resultado.numero_recibo}).",
                )
            )
            return
        item["tipo"] = "falha"
        item["mensagem"] = " ".join(resultado.mensagens) or "Falha não detalhada."
        self.fila.put(("log", f"ERRO: {item['mensagem']}"))

    def _salvar_pdf_no_lote(
        self, resultado: ResultadoEmissao, pasta: Path
    ) -> tuple[Path | None, str]:
        origem = Path(resultado.pdf_path) if resultado.pdf_path else None
        if origem is None or not origem.exists():
            return None, "PDF não encontrado"
        destino = self._destino_livre(pasta, self._nome_pdf(resultado))
        try:
            shutil.copy2(origem, destino)
        except OSError as erro:
            return None, str(erro)
        return destino, ""

    def _destino_livre(self, pasta: Path, nome: str) -> Path:
        destino = pasta / nome
        contador = 2
        while destino.exists():
            destino = pasta / f"{Path(nome).stem} ({contador}){Path(nome).suffix}"
            contador += 1
        return destino

    def _salvar_pdfs_do_lote(self, itens: list[dict]) -> None:
        total = len(itens)
        plural = "s" if total > 1 else ""
        inicial = self._pasta_guias()
        pasta = filedialog.askdirectory(
            parent=self.root,
            title=f"Salvar {'as' if plural else 'a'} guia{plural} em PDF",
            initialdir=str(inicial),
            mustexist=True,
        )
        if not pasta:
            for item in itens:
                item["destino"] = item.get("pdf_origem") or ""
                resultado = item.get("resultado")
                if resultado is not None and item["destino"]:
                    origem_pdf = Path(str(item["destino"]))
                    if origem_pdf.exists():
                        self._registrar_pdf_no_indice(resultado, origem_pdf)
                self._log(
                    f"Salvamento cancelado; o PDF de CT-e {item['numero']} continua em "
                    f"{item['destino']}."
                )
            return
        for item in itens:
            resultado = item.get("resultado")
            if resultado is None:
                item["destino"] = item.get("pdf_origem") or ""
                continue
            destino, erro = self._salvar_pdf_no_lote(resultado, Path(pasta))
            item["destino"] = str(destino) if destino else (item.get("pdf_origem") or "")
            if destino:
                self._log(f"Guia {item['numero']}: PDF salvo em {destino}.")
                if resultado is not None:
                    self._registrar_pdf_no_indice(resultado, destino)
                    self._limpar_temporarios(resultado)
            else:
                item["mensagem"] = erro
                self._log(
                    f"AVISO: guia {item['numero']} emitida, mas o PDF não foi copiado "
                    f"({erro}). Original em {item['destino']}."
                )
        for item in itens:
            destino = item.get("destino")
            if destino and Path(destino).exists():
                self._abrir_pdf(Path(destino))

    def _oficializar_lote(self, itens: list[dict]) -> None:
        """Busca o PDF oficial de cada guia e substitui o PDF entregue."""
        alvos = []
        for item in itens:
            resultado = item.get("resultado")
            if resultado is None or not item.get("destino"):
                continue
            if not resultado.numero_recibo or not resultado.pdf_local:
                continue
            if resultado.ambiente not in ("1", "2"):
                continue
            alvos.append(item)
        if alvos:
            threading.Thread(
                target=self._baixar_oficiais, args=(alvos,), daemon=True
            ).start()

    def _baixar_oficiais(self, itens: list[dict]) -> None:
        # Uma guia por vez: o portal limita consultas e cada download já
        # faz tentativas próprias.
        for item in itens:
            self._baixar_oficial_item(item)

    def _baixar_oficial_item(self, item: dict) -> None:
        resultado: ResultadoEmissao = item["resultado"]
        destino = Path(item["destino"])
        municipio = (
            resultado.dados.emitente.municipio_nome
            if resultado.dados and resultado.dados.emitente
            else ""
        )
        for tentativa in range(1, 4):
            if tentativa > 1:
                time.sleep(30)
            self.fila.put(
                (
                    "log",
                    f"Buscando o PDF oficial do CT-e {item['numero']} "
                    f"(tentativa {tentativa}/3)...",
                )
            )
            try:
                recuperacao = baixar_pdf_recibo(
                    resultado.numero_recibo,
                    config=self.config,
                    ambiente=resultado.ambiente,
                    log=lambda mensagem: self.fila.put(("log", mensagem)),
                    municipio_nome=municipio,
                    gerar_local=False,
                    conferir=False,
                )
            except Exception as erro:  # noqa: BLE001 - a guia local já está entregue
                self.fila.put(
                    (
                        "log",
                        f"AVISO: PDF oficial do CT-e {item['numero']} falhou "
                        f"({type(erro).__name__}: {erro}).",
                    )
                )
                continue
            oficial = recuperacao.pdf_path
            if oficial is None:
                continue
            aplicado, mensagem = self._aplicar_pdf_oficial(
                Path(oficial), destino
            )
            if aplicado:
                item["destino"] = str(aplicado)
                self._registrar_pdf_no_indice(resultado, Path(aplicado))
                self._limpar_temporarios(resultado)
                self.fila.put(
                    (
                        "log",
                        f"PDF oficial aplicado na guia do CT-e "
                        f"{item['numero']}: {aplicado}.",
                    )
                )
            self.fila.put(("log", mensagem))
            return
        self.fila.put(
            (
                "log",
                f"AVISO: o portal não entregou o PDF oficial do CT-e "
                f"{item['numero']}; a guia local (mesmo layout) foi mantida.",
            )
        )

    def _aplicar_pdf_oficial(
        self, oficial: Path, destino: Path
    ) -> tuple[Path | None, str]:
        """Copia o PDF oficial sobre o entregue, tolerando arquivo aberto."""
        if oficial.resolve() == destino.resolve():
            return destino, f"PDF oficial confirmado em {destino}."
        for tentativa in range(1, 6):
            try:
                shutil.copy2(oficial, destino)
                return destino, f"PDF oficial aplicado: {destino}."
            except PermissionError:
                if tentativa < 5:
                    time.sleep(1.2)
            except OSError as erro:
                return None, (
                    f"AVISO: PDF oficial disponível em {oficial}; não copiei "
                    f"para {destino} ({erro})."
                )
        # A guia já foi entregue e está aberta no leitor: com a nova regra,
        # no máximo uma guia por emissão — mantenho o arquivo entregue, que
        # tem o mesmo layout e o QR PIX, sem criar a cópia "(oficial)".
        return None, (
            f"A guia já estava aberta; mantive o único arquivo entregue "
            f"({destino.name}); o PDF oficial traz os mesmos dados."
        )

    # ------------------------------------------------------------------
    # fila e finalização
    # ------------------------------------------------------------------

    def _processar_fila(self) -> None:
        try:
            while True:
                tipo, dado = self.fila.get_nowait()
                if tipo == "log":
                    self._log(dado)
                    baixo = dado.lower()
                    if "captcha" in baixo and "aguardando" in baixo:
                        self.var_status.set(
                            "Aguardando você resolver o captcha no navegador..."
                        )
                    elif "captcha concluído" in baixo:
                        self.var_status.set("Captcha concluído. Continuando emissão...")
                elif tipo == "recibo":
                    self.var_status.set(
                        f"Lote recebido — recibo {dado}. Consultando o processamento..."
                    )
                    self._log(
                        f">>> Recibo {dado} — guarde este número. "
                        "Se precisar retomar depois, clique de novo em 'Emitir guia' "
                        "com o mesmo CT-e: o app consulta esse recibo no portal e não reenvia o lote."
                    )
                elif tipo == "lote_etapa":
                    indice, total = dado
                    self._lote_info = (indice, total)
                    self.var_status.set(f"Emitindo guia {indice} de {total}...")
                elif tipo == "recibo_lote":
                    indice, total, recibo = dado
                    self.var_status.set(
                        f"Guia {indice}/{total}: lote recebido (recibo {recibo}). "
                        "Consultando..."
                    )
                    self._log(f">>> Recibo {recibo} — guia {indice} de {total}.")
                elif tipo == "lote_fim":
                    self._finalizar_lote(dado)
                elif tipo == "erro":
                    self._finalizar_erro(dado)
                elif tipo == "fim":
                    self._finalizar(dado)
                elif tipo == "pdf_preparado":
                    self._pdf_preparado(*dado)
                elif tipo == "chave_situacao":
                    chave, situacao = dado
                    self._definir_situacao(chave, situacao, "pendente")
                elif tipo == "chave_pronta":
                    chave, caminho = dado
                    item = self._item_chave(chave)
                    if item is not None:
                        item["caminho"] = caminho
                        item["erro"] = None
                    self._definir_situacao(chave, "XML pronto", "pronto")
                    self._log(
                        f"{self._rotulo_chave(chave)} baixado: {caminho}"
                    )
                    pendentes = [
                        outro
                        for outro in self.chaves
                        if not outro.get("caminho") and not outro.get("erro")
                    ]
                    if pendentes:
                        self.var_status.set(
                            f"Baixando os CT-es... {len(pendentes)} restante(s)."
                        )
                    else:
                        self.var_status.set("CT-es baixados. Lendo os dados da guia...")
                        self._ler_cte(avisar=False)
                elif tipo == "chave_erro":
                    chave, mensagem = dado
                    item = self._item_chave(chave)
                    if item is not None:
                        item["erro"] = mensagem
                    self._definir_situacao(chave, "Erro — veja o Registro", "erro")
                    self._log(
                        f"ERRO no {self._rotulo_chave(chave)}: {mensagem}"
                    )
                    self.var_status.set(
                        "Não foi possível baixar um dos CT-es. Veja o Registro."
                    )
                elif tipo == "numero_ok":
                    numero, chave, caminho = dado
                    self._chave_do_numero(numero, chave, caminho)
                elif tipo == "numero_erro":
                    numero, mensagem = dado
                    self.var_status.set(f"CT-e nº {numero}: não localizado.")
                    self._log(
                        f"ERRO ao buscar o CT-e nº {numero} no Edocs: {mensagem}"
                    )
                    messagebox.showerror("CT-e não localizado", mensagem)
                elif tipo == "atualizacao_consulta":
                    self._avaliar_atualizacao(dado)
                elif tipo == "atualizacao_disponivel":
                    self.var_status.set(f"Nova versão v{dado.versao} disponível.")
                    self._log(
                        f"Atualização: versão v{dado.versao} publicada no GitHub."
                    )
                    self._avaliar_atualizacao(dado)
                elif tipo == "atualizacao_progresso":
                    self.var_status.set(f"Baixando a atualização: {dado}%")
                elif tipo == "atualizacao_baixada":
                    self._instalar_atualizacao(*dado)
                elif tipo == "atualizacao_erro":
                    self.var_status.set("Atualização: falha na consulta ou no download.")
                    self._log(f"ERRO na atualização: {dado}")
                    messagebox.showerror("Atualização", dado)
        except queue.Empty:
            pass
        self.root.after(120, self._processar_fila)

    def _guias_processadas(self, resultado: ResultadoEmissao) -> list[dict]:
        return [
            guia
            for guia in resultado.guias
            if str(guia.get("codigo") or "") == "0"
        ]

    def _detalhe_guias(self, guias: list[dict]) -> str:
        linhas = []
        for guia in guias:
            numero = guia.get("numero") or ""
            linha = guia.get("linha_digitavel") or ""
            if numero:
                linhas.append(f"Guia: {numero}")
            if linha:
                linhas.append(f"Linha digitável: {linha}")
        return "\n".join(linhas)

    def _acompanhar_recibo(self, resultado: ResultadoEmissao) -> None:
        """Coloca o recibo no painel de acompanhamento (ou reaproveita o existente)."""
        recibo = resultado.numero_recibo or ""
        existente = Acompanhamento._por_recibo.get(recibo)
        if existente is not None:
            self._mostrar_painel_guias()
            self.painel_guias.selecionar(recibo)
            self._log(
                f"A guia do recibo {recibo} já está sendo acompanhada no painel."
            )
            return
        try:
            acompanhamento = Acompanhamento(self, resultado)
        except Exception as erro:
            self._log(
                f"AVISO: não consegui criar o acompanhamento ({erro}); "
                "monitorando em segundo plano."
            )
            self._monitorar_recibo(resultado)
            return
        try:
            self.painel_guias.adicionar(acompanhamento)
            self._mostrar_painel_guias()
        except Exception as erro:
            # O acompanhamento já foi criado (thread ativa): não pode nascer um
            # segundo monitor para o mesmo recibo, senão dois robôs disputam o
            # mesmo perfil do Chromium.
            self._log(
                f"AVISO: o painel não aceitou a linha ({erro}); a guia segue "
                "sendo acompanhada em segundo plano."
            )

    def _finalizar(self, resultado: ResultadoEmissao) -> None:
        self.resultado = resultado
        self._log("")
        self._log("=== Resultado ===")
        for linha in resultado.resumo().splitlines():
            self._log(linha)
        for aviso in resultado.avisos:
            self._log(f"AVISO: {aviso}")
        for mensagem in resultado.mensagens:
            self._log(f"- {mensagem}")
        if resultado.validacao:
            self._log("")
            for linha in resultado.validacao.get("linhas", [])[1:]:
                self._log(linha)

        guias = self._guias_processadas(resultado)
        if resultado.guia_divergente:
            self._quarentenar_pdf(resultado, "a guia divergiu do CT-e;")
            self.var_status.set("CONFERÊNCIA REPROVADA — não pague esta guia.")
            detalhe = [
                "A guia devolvida pelo portal NÃO confere com o CT-e e não deve ser paga.",
                "",
                *[f"- {linha}" for linha in resultado.divergencias],
            ]
            if resultado.numero_recibo:
                detalhe.append(f"\nRecibo do lote: {resultado.numero_recibo}")
            if resultado.retorno_path:
                detalhe.append(f"Retorno oficial: {resultado.retorno_path}")
            detalhe.append(
                "\nConfira o lote no portal GNRE antes de qualquer pagamento. "
                "Nenhum PDF foi gerado."
            )
            messagebox.showerror("Guia divergente — NÃO PAGUE", "\n".join(detalhe))
        elif resultado.sucesso and resultado.pdf_path:
            destino = self._entregar_pdf(resultado)
            if destino is None:
                self.var_status.set("Guia emitida, mas o PDF não foi encontrado.")
                self._log("AVISO: o PDF da guia não foi encontrado para entrega.")
            else:
                self.var_status.set(f"Guia pronta para pagamento: {destino.name}")
                if resultado.pdf_local and resultado.numero_recibo:
                    self._retomar_pdf(resultado, silencioso=True, abrir=False)
        elif guias:
            self.var_status.set(
                "Guia emitida; o portal não entregou o PDF. Use a linha digitável."
            )
            detalhe = [
                "A guia foi processada pelo portal, mas o PDF não foi entregue agora.",
                "",
                self._detalhe_guias(guias),
            ]
            if resultado.numero_recibo:
                detalhe.append(f"\nRecibo do lote: {resultado.numero_recibo}")
            detalhe.append(
                "\nVocê já pode pagar com a linha digitável. O app gera o PDF com esses "
                "dados na hora e continua tentando o PDF oficial em segundo plano; a "
                "guia é entregue e aberta automaticamente."
            )
            faltantes = [m for m in resultado.mensagens if m]
            if faltantes:
                detalhe.append("\n" + "\n".join(faltantes))
            self._retomar_pdf(resultado)
            messagebox.showwarning(
                "Guia emitida — PDF indisponível no portal", "\n".join(detalhe)
            )
        elif resultado.uf_indisponivel:
            self.var_status.set("UF indisponível no portal; o lote pode ser reenviado.")
            detalhe = list(resultado.mensagens) or ["UF indisponível no portal GNRE."]
            if resultado.numero_recibo:
                detalhe.append(f"Recibo do lote: {resultado.numero_recibo}.")
            messagebox.showwarning(
                "GNRE não emitida — UF indisponível", "\n".join(detalhe)
            )
        elif (
            resultado.numero_recibo
            and resultado.situacao
            and str(resultado.situacao.get("codigo") or "") in {"402", "403"}
        ):
            codigo_rejeicao = str(resultado.situacao.get("codigo") or "")
            self.var_status.set(
                f"Guia não emitida — portal/UF rejeitou (recibo {resultado.numero_recibo})."
            )
            detalhe = [
                "Origem: PORTAL/UF — a guia foi rejeitada no processamento; "
                "não é problema de certificado."
            ]
            detalhe += list(resultado.mensagens) or ["O portal não emitiu a guia."]
            detalhe.append(f"\nRecibo do lote: {resultado.numero_recibo}.")
            if codigo_rejeicao == "403":
                self._log(
                    f">>> O portal rejeitou o lote (403, recibo {resultado.numero_recibo}). "
                    "O painel Guias em acompanhamento segue o recibo por até 4 horas "
                    "e emite pelo site do GNRE agora."
                )
                self._acompanhar_recibo(resultado)
                detalhe.append(
                    "O app segue acompanhando esse recibo por até 4 horas e emite "
                    "pelo site do GNRE agora, entregando o PDF sozinho. Se o erro "
                    "persistir, peça a liberação do lote ao portal."
                )
            else:
                detalhe.append(
                    "Esse recibo não gerou guia válida: não há guia para pagar nem para "
                    "baixar. Se os dados estiverem corretos, pode ser instabilidade do "
                    "portal — tente de novo mais tarde."
                )
            messagebox.showerror(
                "Guia não emitida — portal/UF rejeitou", "\n".join(detalhe)
            )
        elif (
            resultado.numero_recibo
            and resultado.situacao
            and str(resultado.situacao.get("codigo") or "") in {"100", "400", "401"}
        ):
            recibo = resultado.numero_recibo
            self.var_status.set(
                f"Lote recebido — recibo {recibo}. Acompanhe em Guias em acompanhamento."
            )
            self._log(
                f">>> Lote recebido (recibo {recibo}) e ainda em processamento. "
                "O painel Guias em acompanhamento segue o portal e entrega o PDF "
                "sozinho; você já pode emitir outra guia agora."
            )
            self._acompanhar_recibo(resultado)
        elif (
            resultado.numero_recibo
            and resultado.situacao
            and str(resultado.situacao.get("codigo") or "") == "404"
        ):
            recibo = resultado.numero_recibo
            self.var_status.set(
                f"Lote com erro no portal (recibo {recibo}). Emitindo pelo site do GNRE..."
            )
            self._log(
                f">>> O portal manteve o recibo {recibo} com erro de processamento "
                "(404 — é do portal, não do certificado). Nenhuma guia foi gerada "
                "ainda; o painel Guias em acompanhamento emite pelo site do GNRE "
                "agora e entrega o PDF sozinho."
            )
            self._acompanhar_recibo(resultado)
            detalhe = list(resultado.mensagens) or [
                "O portal não processou o lote (404)."
            ]
            detalhe.append(f"\nRecibo do lote: {recibo}.")
            detalhe.append(
                "Nenhuma guia foi gerada ainda. O app segue no painel Guias em "
                "acompanhamento: emite pelo site do GNRE agora e entrega o PDF "
                "sozinho. Se o site também não liberar, peça a liberação desse "
                "lote ao portal GNRE."
            )
            messagebox.showwarning("GNRE — lote com erro no portal", "\n".join(detalhe))
        elif resultado.numero_recibo and not (resultado.situacao or {}).get("codigo"):
            # Portal sem resposta (host HTML/fora): nenhum lote foi reenviado,
            # mas o recibo existe — o painel tenta de novo sozinho.
            recibo = resultado.numero_recibo
            self.var_status.set(
                f"Portal sem resposta — recibo {recibo} em acompanhamento."
            )
            self._log(
                f">>> O portal não respondeu sobre o recibo {recibo}; nada foi "
                "reenviado. O painel Guias em acompanhamento tenta de novo "
                "sozinho e entrega o PDF quando o portal voltar."
            )
            self._acompanhar_recibo(resultado)
        elif resultado.ambiente == "portal":
            self.var_status.set("O portal estadual não concluiu a emissão.")
            detalhe = list(resultado.mensagens) or ["Falha não detalhada no portal."]
            mensagem = "\n".join(detalhe)
            complemento = (
                "\n\nO navegador do robô está visível e aguarda a resolução "
                "do captcha até o tempo limite."
                if self._portal_visivel
                else "\n\nSe o portal exigir captcha, o navegador abre sozinho "
                "para você resolver — não precisa ativar nada no menu."
            )
            messagebox.showerror(
                "Emissão pelo portal estadual",
                mensagem + complemento,
            )
        else:
            self.var_status.set("Falha na emissão. Veja o andamento.")
            detalhe = list(resultado.mensagens) or ["Falha não detalhada."]
            origem = resultado.falha_origem
            rotulos = {
                "portal": (
                    "PORTAL GNRE — instabilidade ou erro de processamento do portal "
                    "(não é o certificado)"
                ),
                "certificado": (
                    "CERTIFICADO — recibo de outro certificado ou certificado sem "
                    "habilitação"
                ),
                "dados": "DADOS DO CT-E/UF — confira os dados do CT-e e as regras da UF",
            }
            titulo = {
                "portal": "Falha na GNRE — portal",
                "certificado": "Falha na GNRE — certificado",
                "dados": "Falha na GNRE — dados",
            }.get(origem, "Falha na GNRE")
            if origem in rotulos:
                detalhe.insert(0, f"Origem: {rotulos[origem]}.\n")
            if resultado.numero_recibo:
                detalhe.append(
                    f"O lote já foi recebido pelo portal (recibo {resultado.numero_recibo}). "
                    "O app segue acompanhando o recibo no painel Guias em acompanhamento."
                )
                if origem == "portal":
                    # Falha do portal com recibo existente: nada a reenviar agora;
                    # o painel consulta sozinho e entrega o PDF quando liberar.
                    self._acompanhar_recibo(resultado)
            messagebox.showerror(titulo, "\n".join(detalhe))

        self.em_execucao = False
        self.btn_emitir.configure(state="normal")

    def _finalizar_lote(self, resumo: list[dict]) -> None:
        self.em_execucao = False
        self._lote_info = None
        self.btn_emitir.configure(state="normal")

        total = len(resumo)
        emitidas = [item for item in resumo if item["tipo"] == "ok"]
        if emitidas:
            self._salvar_pdfs_do_lote(emitidas)
            self._oficializar_lote(emitidas)
        com_pdf = [item for item in emitidas if item["destino"]]
        sem_pdf = [
            item
            for item in resumo
            if item["tipo"] == "sem_pdf"
            or (item["tipo"] == "ok" and not item["destino"])
        ]
        divergentes = [item for item in resumo if item["tipo"] == "divergente"]
        pendentes = [item for item in resumo if item["tipo"] == "pendente"]
        indisponiveis = [item for item in resumo if item["tipo"] == "uf"]
        falhas = [item for item in resumo if item["tipo"] == "falha"]

        self._log("")
        self._log("=== Resumo do lote ===")
        rotulos = {
            "ok": "guia pronta",
            "sem_pdf": "emitida sem PDF",
            "divergente": "DIVERGENTE — NÃO PAGUE",
            "pendente": "em processamento",
            "uf": "UF indisponível",
            "falha": "falha",
        }
        for item in resumo:
            linha = f"CT-e {item['numero']}: {rotulos.get(item['tipo'], item['tipo'])}"
            if item["destino"]:
                linha += f" — {item['destino']}"
            elif item["mensagem"]:
                linha += f" — {item['mensagem']}"
            self._log(linha)

        plural_lote = "s" if total > 1 else ""
        plural_pdf = "s" if len(com_pdf) != 1 else ""
        linhas = [
            f"Lote de {total} CT-e{plural_lote}: "
            f"{len(com_pdf)} guia{plural_pdf} com PDF salvo."
        ]
        if com_pdf:
            linhas.append("")
            linhas.append("Guias geradas:")
            for item in com_pdf:
                linhas.append(f"- CT-e {item['numero']}: {item['destino']}")
        if sem_pdf:
            linhas.append("")
            linhas.append("Emitidas sem PDF salvo (pague pela linha digitável):")
            for item in sem_pdf:
                detalhe = item["mensagem"] or "PDF não copiado"
                linhas.append(f"- CT-e {item['numero']}: {detalhe}")
        if pendentes:
            linhas.append("")
            linhas.append("Ainda em processamento no portal:")
            for item in pendentes:
                linhas.append(f"- CT-e {item['numero']}: {item['mensagem']}")
                if item.get("resultado") is not None:
                    self._acompanhar_recibo(item["resultado"])
            linhas.append(
                "O painel Guias em acompanhamento segue esses recibos sozinho e "
                "salva/abre o PDF automaticamente quando o portal concluir."
            )
        if indisponiveis:
            linhas.append("")
            linhas.append("UF indisponível no portal:")
            for item in indisponiveis:
                linhas.append(f"- CT-e {item['numero']}: {item['mensagem']}")
        if falhas:
            linhas.append("")
            linhas.append("Falhas:")
            for item in falhas:
                linhas.append(f"- CT-e {item['numero']}: {item['mensagem']}")
        if divergentes:
            linhas.append("")
            linhas.append("DIVERGENTES — NÃO PAGUE:")
            for item in divergentes:
                linhas.append(f"- CT-e {item['numero']}: {item['mensagem']}")
            linhas.append(
                "Confira esses lotes no portal GNRE antes de qualquer pagamento. "
                "Nenhum PDF foi gerado para eles."
            )
        detalhe = "\n".join(linhas)

        if divergentes:
            self.var_status.set(
                f"Lote concluído: {len(divergentes)} guia(s) divergente(s) — NÃO PAGUE."
            )
            messagebox.showerror("Lote — guias divergentes: NÃO PAGUE", detalhe)
        elif falhas or indisponiveis:
            self.var_status.set(
                f"Lote com pendências: {len(com_pdf)} de {total} guia{plural_lote} com PDF."
            )
            messagebox.showerror("Lote concluído com pendências", detalhe)
        elif pendentes or sem_pdf:
            self.var_status.set(
                f"Lote com pendências: {len(com_pdf)} de {total} guia{plural_lote} com PDF."
            )
            messagebox.showwarning("Lote concluído com pendências", detalhe)
        else:
            self.var_status.set(
                f"Lote concluído: {len(com_pdf)} guia{plural_pdf} com PDF."
            )
            messagebox.showinfo("Lote concluído", detalhe)

    def _finalizar_erro(self, mensagem: str) -> None:
        self._log(f"ERRO: {mensagem}")
        self.var_status.set("Erro inesperado. Veja o andamento.")
        self.em_execucao = False
        self.btn_emitir.configure(state="normal")
        messagebox.showerror("Erro", mensagem)

    def _retomar_pdf(
        self, resultado: ResultadoEmissao, silencioso: bool = False,
        abrir: bool = True,
    ) -> None:
        """Tenta o PDF oficial em segundo plano quando o lote já está processado."""
        if not resultado.numero_recibo or self.config is None:
            return
        self._pdf_retry_id += 1
        meu_id = self._pdf_retry_id
        recibo = resultado.numero_recibo
        ambiente = resultado.ambiente
        ja_impressa = resultado.pdf_path is not None

        def trabalhar() -> None:
            for tentativa in range(1, 4):
                espera = 0 if (tentativa == 1 and not ja_impressa) else (
                    20 if silencioso else 45
                )
                if espera:
                    time.sleep(espera)
                if self._pdf_retry_id != meu_id:
                    return
                self.fila.put(
                    (
                        "log",
                        f"Buscando o PDF do recibo {recibo} em segundo plano "
                        f"(tentativa {tentativa}/3)...",
                    )
                )
                recuperacao = baixar_pdf_recibo(
                    recibo,
                    config=self.config,
                    ambiente=ambiente,
                    log=lambda mensagem: self.fila.put(("log", mensagem)),
                    municipio_nome=(
                        resultado.dados.emitente.municipio_nome
                        if resultado.dados and resultado.dados.emitente
                        else ""
                    ),
                    gerar_local=not silencioso,
                )
                if recuperacao.pdf_path and (
                    not recuperacao.pdf_local or not ja_impressa
                ):
                    self.fila.put(
                        (
                            "pdf_preparado",
                            (
                                meu_id,
                                resultado,
                                recuperacao.pdf_path,
                                recuperacao.validacao,
                                silencioso,
                                abrir,
                            ),
                        )
                    )
                    return
            self.fila.put(
                (
                    "log",
                    "O portal continua sem entregar o PDF; a guia pode ser paga "
                    "pela linha digitável e o PDF pode ser buscado depois.",
                )
            )

        self._log("Tentando baixar o PDF em segundo plano (3 tentativas).")
        threading.Thread(target=trabalhar, daemon=True).start()

    def _monitorar_recibo(self, resultado: ResultadoEmissao) -> None:
        """Segue consultando o portal até a guia sair; entrega e abre sozinho."""
        if (
            self.config is None
            or not resultado.numero_recibo
            or resultado.ambiente not in ("1", "2")
            or self._monitor_recibo == resultado.numero_recibo
        ):
            return
        self._monitor_recibo = resultado.numero_recibo
        meu_id = self._pdf_retry_id
        recibo = resultado.numero_recibo
        ambiente = resultado.ambiente
        resumo = resultado.resumo_lote or {}
        esperado = {
            "valor_esperado": resumo.get("valor"),
            "uf_esperada": resumo.get("uf_favorecida")
            or (resultado.dados.uf_favorecida if resultado.dados else None),
            "cnpj_esperado": resumo.get("cnpj"),
            "chave_esperada": resultado.dados.chave if resultado.dados else None,
        }
        esperado = {chave: valor for chave, valor in esperado.items() if valor}
        municipio = (
            resultado.dados.emitente.municipio_nome
            if resultado.dados and resultado.dados.emitente
            else ""
        )

        def trabalhar() -> None:
            self.fila.put(
                (
                    "log",
                    f"Monitorando o recibo {recibo}: quando o portal concluir, a "
                    "guia é salva e aberta automaticamente.",
                )
            )
            limite = time.monotonic() + 4 * 3600
            proximo_aviso = time.monotonic() + 600
            while time.monotonic() < limite:
                time.sleep(60)
                if self._pdf_retry_id != meu_id:
                    return
                try:
                    recuperacao = baixar_pdf_recibo(
                        recibo,
                        config=self.config,
                        ambiente=ambiente,
                        municipio_nome=municipio,
                        gerar_local=True,
                    )
                except Exception as erro:
                    self.fila.put(
                        (
                            "log",
                            f"Monitor: o portal não respondeu ({erro}); "
                            "consultando de novo em 1 minuto.",
                        )
                    )
                    continue
                if not recuperacao.pdf_path:
                    codigo = str((recuperacao.situacao or {}).get("codigo") or "")
                    if codigo in {"402", "403", "404"} and not guias_pagaveis(
                        recuperacao.guias
                    ):
                        descricao = (recuperacao.situacao or {}).get("descricao") or ""
                        self._monitor_recibo = ""
                        if codigo == "404":
                            texto = (
                                f"O portal descartou o lote do recibo {recibo} "
                                f"(404: {descricao}). Emita de novo para reenviar; "
                                "nada foi pago nem emitido."
                            )
                        else:
                            texto = (
                                f"O portal concluiu o recibo {recibo} sem emitir "
                                f"guia ({codigo}: {descricao}). Não há guia para "
                                "pagar; corrija o motivo e emita de novo."
                            )
                        self.fila.put(("erro", texto))
                        return
                    if time.monotonic() >= proximo_aviso:
                        self.fila.put(
                            (
                                "log",
                                f"Monitor: recibo {recibo} ainda em processamento "
                                "no portal; seguindo...",
                            )
                        )
                        proximo_aviso = time.monotonic() + 600
                    continue
                divergencias = conferir_guias(
                    guias_pagaveis(recuperacao.guias), **esperado
                )
                if divergencias:
                    self._monitor_recibo = ""
                    self.fila.put(
                        (
                            "erro",
                            "A guia do recibo "
                            + recibo
                            + " não confere com o CT-e; nenhum PDF foi entregue.\n\n- "
                            + "\n- ".join(divergencias),
                        )
                    )
                    return
                resultado.situacao = recuperacao.situacao
                resultado.guias = recuperacao.guias
                self._monitor_recibo = ""
                self.fila.put(
                    (
                        "pdf_preparado",
                        (
                            meu_id,
                            resultado,
                            recuperacao.pdf_path,
                            recuperacao.validacao,
                            bool(resultado.pdf_path),
                            not bool(resultado.pdf_path),
                        ),
                    )
                )
                return

        threading.Thread(target=trabalhar, daemon=True).start()

    def _pdf_preparado(
        self,
        meu_id: int,
        resultado: ResultadoEmissao,
        caminho: Path,
        validacao: dict | None = None,
        silencioso: bool = False,
        abrir: bool = True,
    ) -> None:
        if meu_id != self._pdf_retry_id:
            return
        self._log(f"PDF obtido: {caminho}.")
        if validacao:
            resultado.validacao = validacao
            for linha in validacao.get("linhas", []):
                self._log(linha)
            if not validacao.get("ok", True):
                self._quarentenar_pdf(resultado, "a guia divergiu do CT-e;")
                self.var_status.set("CONFERÊNCIA REPROVADA — não pague esta guia.")
                messagebox.showerror(
                    "Guia divergente — NÃO PAGUE",
                    "\n".join(validacao.get("linhas", []))
                    + "\n\nRelatório: "
                    + str(validacao.get("relatorio") or "")
                    + (
                        f"\n\nO PDF foi retido como: {resultado.pdf_path}"
                        if resultado.pdf_path
                        else ""
                    ),
                )
                return
        if silencioso:
            alvo = Path(resultado.pdf_path) if resultado.pdf_path else None
            if alvo and alvo.exists():
                aplicado, mensagem = self._aplicar_pdf_oficial(
                    Path(caminho), alvo
                )
                if aplicado:
                    resultado.pdf_path = aplicado
                    self._registrar_pdf_no_indice(resultado, aplicado)
                    self._limpar_temporarios(resultado)
                self._log(mensagem)
                if aplicado:
                    self.var_status.set(
                        f"Guia final pronta para pagamento: {aplicado.name}"
                    )
                    # Guia já entregue e aberta: o oficial entra em silêncio,
                    # sem abrir uma segunda janela do mesmo documento.
                    if abrir:
                        self._abrir_pdf(aplicado)
            else:
                self._log(f"PDF oficial confirmado em {caminho}.")
            return
        resultado.pdf_path = caminho
        destino = self._entregar_pdf(resultado)
        if destino is None:
            return
        self.var_status.set(f"Guia pronta para pagamento: {destino.name}")

    def _pasta_guias(self) -> Path:
        if self.config is None:
            pasta = DADOS_DIR / "guias"
        else:
            pasta = self.config.pasta_guias or self.config.pasta_saida
        if not pasta.is_absolute():
            pasta = DADOS_DIR / pasta
        pasta.mkdir(parents=True, exist_ok=True)
        return pasta

    def _quarentenar_pdf(self, resultado: ResultadoEmissao, motivo: str) -> None:
        """Tira de circulação um PDF que não confere com o CT-e."""
        origem = Path(resultado.pdf_path) if resultado.pdf_path else None
        if origem is None or not origem.exists():
            return
        pasta = origem.parent / "diagnosticos"
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            destino = (
                pasta
                / f"{time.strftime('%Y%m%d_%H%M%S')}_{origem.stem}_NAO_PAGUE.pdf"
            )
            shutil.move(str(origem), destino)
        except OSError as erro:
            self._log(f"AVISO: não consegui reter o PDF divergente ({erro}).")
            return
        resultado.pdf_path = destino
        self.pdf_path = destino
        self._log(f"ERRO: {motivo} PDF retido como NÃO PAGUE em {destino}.")

    def _entregar_pdf(
        self, resultado: ResultadoEmissao, abrir: bool = True
    ) -> Path | None:
        origem = Path(resultado.pdf_path) if resultado.pdf_path else None
        if origem is None or not origem.exists():
            self._log("AVISO: o PDF da guia não foi encontrado para entrega.")
            return None
        pasta = self._pasta_guias()
        nome = self._nome_pdf(resultado)
        candidato = pasta / nome
        if origem.resolve().parent == pasta.resolve() and origem.name == nome:
            destino = origem
        else:
            destino = None
            if candidato.exists():
                try:
                    shutil.copy2(origem, candidato)
                    destino = candidato
                except OSError as erro:
                    # Guia aberta no leitor de PDF: usa um nome amigável livre
                    # em vez de expor o nome técnico com a chave do CT-e.
                    self._log(
                        f"AVISO: não foi possível atualizar {candidato.name} "
                        f"({erro}); salvando a guia com outro nome."
                    )
            if destino is None:
                destino = self._destino_livre(pasta, nome)
                try:
                    shutil.copy2(origem, destino)
                except OSError as erro:
                    self._log(
                        f"AVISO: não foi possível copiar o PDF ({erro}); "
                        f"entregando {origem}."
                    )
                    destino = origem
        resultado.pdf_path = destino
        self.pdf_path = destino
        self._registrar_pdf_no_indice(resultado, destino)
        self._limpar_temporarios(resultado)
        self._log(f"Guia pronta para pagamento: {destino}")
        if abrir:
            self._abrir_pdf(destino)
        return destino

    def _tentar_site_em_falha(
        self, caminho: str, dados: DadosCTe | None, resultado: ResultadoEmissao
    ) -> ResultadoEmissao:
        """Lote do WS morreu sem guia: emite pelo site nacional do GNRE."""
        if resultado is None or resultado.sucesso or resultado.guia_divergente:
            return resultado
        if getattr(resultado, "_site_tentado", False):
            return resultado
        if resultado.pdf_path or self._guias_processadas(resultado):
            return resultado
        if resultado.uf_indisponivel:
            return resultado
        codigo = str((resultado.situacao or {}).get("codigo") or "")
        if codigo == "404":
            # 404 de CT-e que já tem guia no histórico: entrega o PDF na hora.
            chave = getattr(dados, "chave", "") if dados is not None else ""
            item = self._item_do_indice(chave) if chave else None
            pdf = item.get("pdf") if item is not None else None
            if pdf and Path(str(pdf)).exists():
                site = self._emitir_pelo_site(caminho, dados)
                setattr(resultado, "_site_tentado", True)
                if site is not None and site.sucesso and site.pdf_path:
                    return site
            return resultado
        if codigo in {"100", "400", "401", "403", "603"}:
            # Pendente (100/400/401), guia invalidada no processamento (403)
            # ou recibo de outro certificado (603): o painel trata e aciona o
            # robô do site na hora. Emitir aqui poderia duplicar a guia.
            return resultado
        if self._falha_transitoria(resultado):
            # 429/portal fora do ar/queda de comunicação: repetir depois é
            # seguro e barato; emitir pelo site agora pode duplicar a guia.
            setattr(resultado, "_site_tentado", True)
            uf = str(getattr(dados, "uf_favorecida", "") or "")
            if not uf and resultado.dados is not None:
                uf = str(getattr(resultado.dados, "uf_favorecida", "") or "")
            self._registrar_diagnostico_uf(uf, self._log)
            self._log(
                "AVISO: o portal limitou ou não respondeu; nada foi emitido. "
                "Aguarde alguns segundos e clique em Emitir de novo — o app "
                "reaproveita o recibo, se o lote tiver sido aceito."
            )
            return resultado
        resumo = resultado.resumo_lote or {}
        if getattr(resultado, "numero_recibo", "") and not codigo:
            # O recibo existe, mas o portal não disse a situação (host fora,
            # página HTML de erro): o lote pode estar vivo; emitir pelo site
            # agora duplicaria a guia.
            setattr(resultado, "_site_tentado", True)
            self._log(
                f"AVISO: o recibo {resultado.numero_recibo} não respondeu; nada "
                "foi emitido. Aguarde alguns instantes e clique em Emitir de "
                "novo — o app consulta o mesmo recibo antes de reenviar."
            )
            return resultado
        site = self._emitir_pelo_site(
            caminho,
            dados,
            vencimento=resumo.get("data_vencimento"),
            pagamento=resumo.get("data_pagamento"),
            tipo_doc_origem=resumo.get("documento_tipo"),
            detalhamento=resumo.get("detalhamento"),
        )
        setattr(resultado, "_site_tentado", True)
        if site is not None and site.sucesso and site.pdf_path:
            return site
        return resultado

    def _emitir_pelo_site(
        self,
        caminho: str,
        dados: DadosCTe | None = None,
        vencimento=None,
        pagamento=None,
        liberar=None,
        tipo_doc_origem: str | None = None,
        detalhamento: str | None = None,
        cancelar=None,
    ) -> ResultadoEmissao | None:
        """Fallback do WS travado: site nacional do GNRE, válido para toda UF."""
        if portal_guia is None:
            return None
        registrar = lambda mensagem: self.fila.put(("log", mensagem))
        # As informações do CT-e saem sempre do XML, relido agora — o objeto
        # em memória pode estar velho quando o painel chama esta rotina.
        try:
            dados = ler_cte_xml(caminho)
        except Exception:
            pass
        if dados is not None and dados.chave:
            item = self._item_do_indice(dados.chave)
            if item is not None:
                pdf = item.get("pdf")
                if pdf and Path(str(pdf)).exists():
                    resultado = ResultadoEmissao(
                        sucesso=True,
                        ambiente=str(item.get("ambiente") or "1"),
                        dados=dados,
                        pdf_path=Path(str(pdf)),
                    )
                    resultado.pdf_local = False
                    resultado.numero_controle = str(
                        item.get("numero_controle") or ""
                    )
                    resultado.linha_digitavel = str(item.get("linha_digitavel") or "")
                    resultado.avisos.append(
                        "Guia já registrada no histórico; reaproveitei o PDF existente."
                    )
                    registrar(
                        f">>> CT-e já tem guia registrada ({Path(str(pdf)).name}); "
                        "entregando sem emitir de novo."
                    )
                    return resultado
                registrar(
                    "AVISO: este CT-e já consta como emitido no histórico; "
                    "não vou emitir outra guia pelo site."
                )
                return None
        uf = (dados.uf_favorecida if dados is not None else "") or ""
        self._registrar_diagnostico_uf(uf, registrar)
        if liberar is not None:
            registrar(
                ">>> Robô do site iniciado em paralelo com o lote"
                + (f" (UF {uf})" if uf else "")
                + "; ele só emite se o lote travar ou falhar."
            )
        else:
            registrar(
                ">>> O lote do WS não devolveu o PDF"
                + (f" (UF {uf})" if uf else "")
                + "; emitindo pelo site do GNRE agora."
            )
        chave_site = str(getattr(dados, "chave", "") or "")
        if chave_site:
            with self._site_em_curso_lock:
                self._site_em_curso[chave_site] = time.monotonic()
        try:
            resultado = portal_guia.emitir(
                caminho,
                dados=dados,
                log=registrar,
                visivel=self._portal_visivel,
                nacional=True,
                vencimento=vencimento,
                pagamento=pagamento,
                liberar=liberar,
                tipo_doc_origem=tipo_doc_origem,
                detalhamento=detalhamento,
                cancelar=cancelar,
            )
        finally:
            if chave_site:
                with self._site_em_curso_lock:
                    self._site_em_curso.pop(chave_site, None)
        if resultado.sucesso and resultado.pdf_path:
            resultado.ambiente = "1"
            resultado.falha_origem = ""
            setattr(resultado, "origem_site", True)
            resultado.avisos.append(
                "Guia emitida pelo site do GNRE; o lote do WS foi abandonado "
                "(sem reenvio) para não duplicar a guia."
            )
            registrar(">>> Guia emitida pelo site; entregando o PDF.")
        elif callable(cancelar) and cancelar():
            registrar(">>> Guia do lote já entregue; robô do site encerrado sem emitir.")
        else:
            detalhe = " | ".join(resultado.mensagens) or "sem detalhe"
            registrar(f"AVISO: o site do GNRE não concluiu ({detalhe}).")
        return resultado

    def _site_em_curso_ativo(self, chave: str) -> bool:
        if not chave:
            return False
        with self._site_em_curso_lock:
            return chave in self._site_em_curso

    def _falha_transitoria(self, resultado: ResultadoEmissao) -> bool:
        """Falha que pode se resolver repetindo depois, sem emitir pelo site.

        O 429 nem chega ao serviço (o lote não existe), e um derrubamento do
        portal ou timeout deixa dúvida se o lote foi aceito — nos dois casos,
        acionar o robô do site agora pode criar uma guia dupla (caso 4467).
        """
        texto = " ".join(resultado.mensagens or [])
        if not texto:
            return False
        marcas = (
            "429",
            "limitou as requisições",
            "site do GNRE está fora do ar",
            "Falha de comunicação",
            "HTTP 502",
            "HTTP 503",
            "HTTP 504",
        )
        return any(marca in texto for marca in marcas)

    def _registrar_diagnostico_uf(self, uf: str, registrar) -> None:
        """Status rápido da UF no portal, só para apontar onde está o problema."""
        if not uf:
            return
        valor = self._uf_diagnostico_valor(uf)
        if valor is None:
            registrar(
                f"Diagnóstico: a UF {uf} não informou disponibilidade no portal."
            )
            return
        comunicacao, requisicao = valor
        if comunicacao == "A" and requisicao == "A":
            registrar(
                f"Diagnóstico: UF {uf} comunicação A, requisição A — a UF está "
                "ok; o problema está no processamento do lote (WS) ou na geração."
            )
        else:
            registrar(
                f"Diagnóstico: UF {uf} comunicação {comunicacao or '?'}, "
                f"requisição {requisicao or '?'} — o problema está na UF; o "
                "site pode não gerar a guia enquanto ela estiver indisponível."
            )

    def _uf_diagnostico_valor(self, uf: str) -> tuple[str, str] | None:
        agora = time.monotonic()
        with self._uf_diagnostico_lock:
            guardado = self._uf_diagnostico.get(uf)
            if guardado is not None and guardado[0] > agora:
                return guardado[1]
        valor = None
        try:
            valor = disponibilidade_uf(uf, config=self.config, ambiente="1")
        except Exception:
            valor = None
        with self._uf_diagnostico_lock:
            self._uf_diagnostico[uf] = (agora + 90.0, valor)
        return valor

    def _certificado_mais_rapido(self, uf: str, ambiente: str, registrar):
        """Dispara a consulta de configuração da UF nos dois certificados e usa
        o que responder primeiro (o 429 é por CNPJ, então sair juntos é seguro).
        Nada do CT-e é enviado aqui; é só a chamada autenticada de validação.
        """
        uf = (uf or "").strip().upper()
        if not uf or self.config is None:
            return None
        guardados = [
            item
            for item in certificados_guardados(CONFIG_PATH)
            if item.get("pfx_path")
        ]
        if len(guardados) < 2:
            return None
        chave = (ambiente, uf)
        with self._cert_rapido_lock:
            guardado = self._cert_rapido.get(chave)
            indice = guardado[1] if guardado is not None and guardado[0] > time.monotonic() else None
        if indice is not None:
            item = next((i for i in guardados if i["indice"] == indice), None)
            if item is not None:
                try:
                    cert = carregar_certificado(
                        item["pfx_path"], senha_guardada(CONFIG_PATH, indice)
                    )
                except Exception:
                    pass
                else:
                    setattr(cert, "_gnre_indice", indice)
                    return cert

        respostas: queue.Queue = queue.Queue()
        timeout_prova = min(int(self.config.timeout or 30), 20)
        verificar = self.config.verificar_ssl

        def prova(item) -> None:
            inicio = time.monotonic()
            try:
                cert = carregar_certificado(
                    item["pfx_path"], senha_guardada(CONFIG_PATH, item["indice"])
                )
                with ClienteGNRE(
                    cert,
                    ambiente=ambiente,
                    timeout=timeout_prova,
                    verificar_ssl=verificar,
                ) as cli:
                    cli.consultar_config_uf(uf, tentativas=1, ritmo=False)
                respostas.put((item, cert, time.monotonic() - inicio, None))
            except Exception as erro:
                respostas.put((item, None, time.monotonic() - inicio, erro))

        for item in guardados:
            threading.Thread(target=prova, args=(item,), daemon=True).start()

        limite = time.monotonic() + timeout_prova + 5
        vencedor = None
        bonus = None
        restantes = len(guardados)
        while restantes:
            if vencedor is not None:
                # O perdedor só rende uma linha de log; não segura a emissão.
                if bonus is None:
                    bonus = time.monotonic() + 0.5
                elif time.monotonic() >= bonus:
                    break
            elif time.monotonic() >= limite:
                break
            try:
                item, cert, duracao, erro = respostas.get(timeout=0.1)
            except queue.Empty:
                continue
            restantes -= 1
            if erro is None and vencedor is None:
                vencedor = (item, cert)
                registrar(
                    f"Corrida de certificados: {item['nome']} respondeu primeiro "
                    f"em {duracao:.2f}s (CNPJ "
                    f"{getattr(cert, 'cnpj', '') or item['cnpj'] or '?'}); "
                    "emitindo com ele."
                )
            elif erro is None:
                registrar(
                    f"Corrida de certificados: {item['nome']} também respondeu "
                    f"({duracao:.2f}s); fica para a rotação."
                )
            else:
                registrar(
                    f"Corrida de certificados: {item['nome']} não respondeu "
                    f"({erro}); fica para a rotação."
                )
        if vencedor is None:
            registrar(
                "Corrida de certificados: nenhum respondeu à consulta da UF; "
                "seguindo com o certificado ativo."
            )
            return None
        item, cert = vencedor
        setattr(cert, "_gnre_indice", item["indice"])
        with self._cert_rapido_lock:
            self._cert_rapido[chave] = (time.monotonic() + 180.0, item["indice"])
        return cert

    def _item_do_indice(self, chave: str, tolerante: bool = True) -> dict | None:
        if self.config is None or self.config.indice_guias is None or not chave:
            return None
        bruto = ler_indice_guias(self.config, tolerante=tolerante)
        for ambiente in ("1", "2"):
            item = bruto.get(f"{ambiente}:{chave}")
            if isinstance(item, dict):
                return item
        return None

    def _registrar_pdf_no_indice(
        self, resultado: ResultadoEmissao, destino: Path
    ) -> None:
        """Grava a guia no histórico somente quando o PDF é entregue.

        Recebimento de lote não entra no histórico: só a guia que chegou em PDF
        (e foi mostrada ao usuário) conta para a guarda de duplicidade.
        """
        if (
            self.config is None
            or self.config.indice_guias is None
            or resultado.ambiente not in ("1", "2")
            or resultado.dados is None
        ):
            return
        dados = resultado.dados
        chave = dados.chave or ""
        if not chave:
            return
        guias = guias_pagaveis(resultado.guias) if resultado.guias else []
        guia = guias[0] if guias else {}
        resumo = resultado.resumo_lote or {}
        valores = {
            "uf": str(resumo.get("uf_favorecida") or dados.uf_favorecida or ""),
            "recibo": resultado.numero_recibo or "",
            "cte": dados.numero or "",
            "numero_controle": resultado.numero_controle
            or str(guia.get("numero") or ""),
            "linha_digitavel": resultado.linha_digitavel
            or str(guia.get("linha_digitavel") or ""),
            "valor": str(
                guia.get("valor")
                or resumo.get("valor")
                or getattr(resultado, "valor", "")
                or ""
            ),
            "valor_mercadoria": (
                f"{dados.valor_mercadoria:.2f}"
                if dados.valor_mercadoria is not None
                else ""
            ),
            "valor_cte": (
                f"{dados.valor_cte:.2f}" if dados.valor_cte is not None else ""
            ),
            "data_vencimento": str(
                guia.get("data_vencimento") or resumo.get("data_vencimento") or ""
            ),
            "xml": dados.caminho or "",
            "pdf": str(destino),
        }
        if getattr(resultado, "origem_site", False):
            valores["manual"] = True
            valores["origem"] = "site"
        valores = {campo: valor for campo, valor in valores.items() if valor}

        def registrar(indice: dict):
            chave_indice = f"{resultado.ambiente}:{chave}"
            item = indice.get(chave_indice)
            if not isinstance(item, dict):
                item = {"chave": chave, "ambiente": resultado.ambiente}
                indice[chave_indice] = item
            if all(item.get(campo) == valor for campo, valor in valores.items()):
                return False
            item.update(valores)
            item["emitida_em"] = datetime.now().isoformat(timespec="seconds")
            return True

        try:
            atualizar_indice_guias(self.config, registrar, tolerante=True)
        except OSError as erro:
            self._log(f"AVISO: não registrei o PDF no histórico ({erro}).")

    def _limpar_temporarios(self, resultado: ResultadoEmissao) -> None:
        """Apaga lote/retornos do CT-e entregue; o PDF final fica na pasta das guias."""
        if self.config is None:
            return
        pasta = Path(self.config.pasta_temporarios)
        if not pasta.is_dir():
            return
        prefixos = []
        chave = resultado.dados.chave if resultado.dados else ""
        if chave:
            prefixos.append(f"GNRE_{chave}_")
        recibo = resultado.numero_recibo or ""
        if recibo:
            prefixos.append(f"GNRE_recibo_{recibo}_")
        if not prefixos:
            return
        removidos = 0
        for arquivo in pasta.glob("GNRE_*"):
            if not any(arquivo.name.startswith(prefixo) for prefixo in prefixos):
                continue
            if arquivo.suffix.lower() not in {".xml", ".txt", ".pdf"}:
                continue
            try:
                arquivo.unlink()
                removidos += 1
            except OSError:
                continue
        if removidos:
            self._log(f"Temporários removidos ({removidos} arquivo(s)).")

    def _abrir_pdf(self, caminho: Path) -> None:
        try:
            os.startfile(str(caminho))
        except OSError as erro:
            self._log(f"AVISO: não foi possível abrir o PDF automaticamente ({erro}).")

    def _nome_pdf(self, resultado: ResultadoEmissao) -> str:
        uf = ""
        numero = ""
        if resultado.resumo_lote:
            uf = str(resultado.resumo_lote.get("uf_favorecida") or "")
        if resultado.dados:
            numero = resultado.dados.numero or ""
            uf = uf or (resultado.dados.uf_favorecida or "")
        if (not uf or not numero) and resultado.numero_recibo and self.config:
            uf_lote, numero_lote = detalhes_do_recibo(
                self.config.pasta_temporarios, resultado.numero_recibo
            )
            uf = uf or uf_lote
            numero = numero or numero_lote
        numero = numero_do_documento(numero)
        partes = ["Guia"]
        if uf:
            partes.append(uf)
        if numero:
            partes.append(f"CTE {numero}")
        if len(partes) == 1:
            partes.append(resultado.numero_recibo or "GNRE")
        nome = re.sub(r'[\\/:*?"<>|]', "", " - ".join(partes))
        return nome + ".pdf"

    def _fechar(self) -> None:
        if self.em_execucao and not messagebox.askyesno(
            "Sair", "Há uma emissão em andamento. Deseja fechar mesmo assim?"
        ):
            return
        self._salvar_estado_janela()
        self.root.destroy()

    # ------------------------------------------------------------------
    # log
    # ------------------------------------------------------------------

    def _tag_do_log(self, mensagem: str) -> str:
        texto = mensagem.strip()
        baixo = texto.lower()
        if texto.startswith(">>>"):
            return "recibo"
        if texto.startswith("="):
            return "titulo"
        if texto.startswith("ERRO") or "falha" in baixo:
            return "erro"
        if texto.startswith("AVISO"):
            return "aviso"
        if baixo.startswith("pdf:") or any(
            chave in baixo
            for chave in (
                "pdf salvo",
                "pdf obtido",
                "pdf da guia gravado",
                "processamento concluído",
                "certificado atualizado",
            )
        ):
            return "ok"
        return "info"

    def _log(self, mensagem: str) -> None:
        self.txt_log.configure(state="normal")
        if mensagem.strip():
            tag = self._tag_do_log(mensagem)
            for indice, parte in enumerate(mensagem.splitlines()):
                if indice == 0:
                    self.txt_log.insert("end", f"{datetime.now():%H:%M}", "hora")
                    self.txt_log.insert("end", "   ")
                else:
                    self.txt_log.insert("end", " " * 8)
                self.txt_log.insert("end", parte + "\n", tag)
        else:
            self.txt_log.insert("end", "\n", "espaco")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        try:
            if LOG_PATH.exists() and LOG_PATH.stat().st_size > 5_000_000:
                os.replace(LOG_PATH, LOG_PATH.with_name(LOG_PATH.name + ".1"))
            with LOG_PATH.open("a", encoding="utf-8") as arquivo:
                arquivo.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} {mensagem}\n")
        except OSError:
            pass

    def _limpar_log(self) -> None:
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")


class DialogoCertificado(Janela):
    """Certificados guardados (senha protegida pelo DPAPI) e o certificado ativo."""

    COLUNAS = (
        ("nome", "Certificado", 240, "w"),
        ("cnpj", "CNPJ", 155, "w"),
        ("validade", "Validade", 90, "center"),
    )

    def __init__(self, master: tk.Tk, app: "AppGNRE"):
        super().__init__(master)
        self.app = app
        self.title("Certificados digitais")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()
        self._itens: dict[str, dict] = {}

        self.configure(bg=CARTAO)
        Quadro(self, bg=ACENTO, height=3).pack(fill="x", side="top")
        moldura = ttk.Frame(self, padding=18)
        moldura.pack(fill="both", expand=True)

        ttk.Label(
            moldura,
            text="Certificados digitais",
            style="Secao.TLabel",
            font=(app.fonte, 13, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            moldura,
            text=(
                "Escolha o certificado que o app usa para emitir. As senhas ficam "
                "guardadas e protegidas pelo Windows (DPAPI)."
            ),
            style="Legenda.TLabel",
            wraplength=520,
            justify="left",
        ).pack(anchor="w", pady=(2, 10))

        self.lista = ttk.Treeview(
            moldura,
            columns=[coluna[0] for coluna in self.COLUNAS],
            show="headings",
            style="Chaves.Treeview",
            selectmode="browse",
            height=4,
        )
        for chave, titulo, largura, ancora in self.COLUNAS:
            self.lista.heading(chave, text=titulo)
            self.lista.column(chave, width=largura, anchor=ancora, stretch=False)
        self.lista.pack(fill="x")
        self.lista.bind("<Double-1>", lambda _evento: self._usar())
        self.lista.bind("<Return>", lambda _evento: self._usar())

        botoes = ttk.Frame(moldura)
        botoes.pack(fill="x", pady=(10, 0))
        self.btn_usar = ttk.Button(
            botoes,
            text="Usar selecionado",
            style="Acao.TButton",
            command=self._usar,
        )
        self.btn_usar.pack(side="left")
        ttkb.Button(
            botoes,
            text="Definir senha",
            bootstyle="secondary",
            command=self._senha,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            botoes,
            text="Adicionar certificado...",
            bootstyle="secondary",
            command=self._adicionar,
        ).pack(side="left", padx=(8, 0))
        ttkb.Button(
            botoes,
            text="Fechar",
            bootstyle="secondary",
            command=self.destroy,
        ).pack(side="right")

        self.bind("<Escape>", lambda _evento: self.destroy())
        self._carregar()

        self.update_idletasks()
        largura = self.winfo_width()
        altura = self.winfo_height()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - largura) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - altura) // 3)
        self.geometry(f"+{x}+{y}")

    # ------------------------------------------------------------------

    def _carregar(self) -> None:
        self.lista.delete(*self.lista.get_children())
        self._itens = {}
        for item in certificados_guardados(CONFIG_PATH):
            cnpj = item["cnpj"]
            if len(cnpj) == 14 and cnpj.isdigit():
                cnpj = f"{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}"
            validade = ""
            try:
                cert = carregar_certificado(
                    item["pfx_path"], senha_guardada(CONFIG_PATH, item["indice"])
                )
                validade = f"{cert.validade:%d/%m/%Y}"
                if not cnpj:
                    cnpj = cert.cnpj
            except Exception:
                validade = "senha inválida"
            rotulo = ("● " if item["ativo"] else "   ") + item["nome"]
            iid = self.lista.insert("", "end", values=(rotulo, cnpj or "-", validade))
            self._itens[iid] = item
            if item["ativo"]:
                self.lista.selection_set(iid)
                self.lista.focus(iid)
        self.btn_usar.configure(state="normal" if self._itens else "disabled")

    def _selecionado(self) -> dict | None:
        selecao = self.lista.selection()
        return self._itens.get(selecao[0]) if selecao else None

    def _usar(self) -> None:
        item = self._selecionado()
        if item is None:
            messagebox.showwarning(
                "Aviso", "Selecione um certificado na lista.", parent=self
            )
            return
        if item["ativo"]:
            self.destroy()
            return
        try:
            usar_certificado(CONFIG_PATH, item["indice"])
        except Exception as erro:
            messagebox.showerror("Erro ao trocar", str(erro), parent=self)
            return
        self.app._log(f"Certificado ativo: {item['nome']}")
        self.destroy()
        self.app._carregar_contexto()

    def _senha(self) -> None:
        item = self._selecionado()
        if item is None:
            messagebox.showwarning(
                "Aviso", "Selecione um certificado na lista.", parent=self
            )
            return
        senha = self._pedir_senha(
            "Senha do certificado", f"Informe a senha de {item['nome']}."
        )
        if senha is None:
            return
        try:
            cert = carregar_certificado(item["pfx_path"], senha)
        except Exception as erro:
            messagebox.showerror("Certificado inválido", str(erro), parent=self)
            return
        try:
            salvar_certificado_config(
                CONFIG_PATH,
                item["pfx_path"],
                senha,
                cnpj=cert.cnpj,
                razao=cert.razao_social,
                ativar=item["ativo"],
            )
        except Exception as erro:
            messagebox.showerror("Erro ao salvar", str(erro), parent=self)
            return
        self.app._log(
            f"Senha do certificado guardada: {cert.razao_social} | CNPJ {cert.cnpj}"
        )
        if item["ativo"]:
            self.app._carregar_contexto()
        self._carregar()

    def _adicionar(self) -> None:
        arquivo = filedialog.askopenfilename(
            parent=self,
            title="Selecionar certificado e-CNPJ",
            initialdir=self.app._pasta_dialogo("pasta_pfx", DADOS_DIR) or None,
            filetypes=[
                ("Certificado digital", "*.pfx *.p12"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not arquivo:
            return
        self.app._lembrar_pasta("pasta_pfx", arquivo)
        senha = self._pedir_senha(
            "Adicionar certificado", f"Informe a senha de {Path(arquivo).name}."
        )
        if senha is None:
            return
        try:
            cert = carregar_certificado(arquivo, senha)
        except Exception as erro:
            messagebox.showerror("Certificado inválido", str(erro), parent=self)
            return

        origem = Path(arquivo).resolve()
        destino = (DADOS_DIR / origem.name).resolve()
        if origem != destino:
            try:
                shutil.copy2(origem, destino)
            except OSError as erro:
                messagebox.showerror(
                    "Erro ao copiar",
                    f"Não foi possível guardar o certificado em {DADOS_DIR}: {erro}",
                    parent=self,
                )
                return
            caminho = str(destino)
        else:
            caminho = str(origem)

        try:
            salvar_certificado_config(
                CONFIG_PATH,
                caminho,
                senha,
                cnpj=cert.cnpj,
                razao=cert.razao_social,
                ativar=True,
            )
        except Exception as erro:
            messagebox.showerror("Erro ao salvar", str(erro), parent=self)
            return

        self.app._log(
            f"Certificado guardado e ativo: {cert.razao_social} | CNPJ {cert.cnpj} | "
            f"válido até {cert.validade:%d/%m/%Y}"
        )
        self.app._carregar_contexto()
        self._carregar()

    def _pedir_senha(self, titulo: str, mensagem: str) -> str | None:
        caixa = tk.Toplevel(self)
        caixa.title(titulo)
        caixa.configure(bg=CARTAO)
        caixa.resizable(False, False)
        caixa.transient(self)
        caixa.grab_set()

        moldura = ttk.Frame(caixa, padding=16)
        moldura.pack(fill="both", expand=True)
        ttk.Label(
            moldura,
            text=mensagem,
            style="Legenda.TLabel",
            wraplength=360,
            justify="left",
        ).pack(anchor="w")

        var_senha = tk.StringVar()
        var_mostrar = tk.BooleanVar(value=False)
        frame = ttk.Frame(moldura)
        frame.pack(fill="x", pady=(8, 0))
        entrada = ttk.Entry(
            frame, textvariable=var_senha, show="*", width=30, style="Campo.TEntry"
        )
        entrada.pack(side="left")
        ttkb.Checkbutton(
            frame,
            text="Mostrar",
            variable=var_mostrar,
            bootstyle="primary",
            command=lambda: entrada.configure(show="" if var_mostrar.get() else "*"),
        ).pack(side="left", padx=(8, 0))

        resposta: dict[str, str | None] = {"senha": None}

        def confirmar(_evento=None) -> None:
            resposta["senha"] = var_senha.get()
            caixa.destroy()

        def cancelar(_evento=None) -> None:
            caixa.destroy()

        botoes = ttk.Frame(moldura)
        botoes.pack(fill="x", pady=(12, 0))
        ttkb.Button(
            botoes, text="Cancelar", bootstyle="secondary", command=cancelar
        ).pack(side="right")
        ttk.Button(
            botoes, text="Confirmar", style="Acao.TButton", command=confirmar
        ).pack(side="right", padx=(0, 8))
        caixa.bind("<Return>", confirmar)
        caixa.bind("<Escape>", cancelar)

        entrada.focus_set()
        caixa.update_idletasks()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - caixa.winfo_width()) // 2)
        y = self.winfo_rooty() + max(0, (self.winfo_height() - caixa.winfo_height()) // 3)
        caixa.geometry(f"+{x}+{y}")
        self.wait_window(caixa)
        senha = (resposta["senha"] or "").strip()
        return senha or None


class DialogoEdocs(Janela):
    """Conta do portal Edocs; a senha fica protegida pelo DPAPI do Windows."""

    def __init__(self, master: tk.Tk, app: "AppGNRE"):
        super().__init__(master)
        self.app = app
        self.title("Conta do portal Edocs")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()

        self.conta_salva = carregar_conta(DADOS_DIR)
        self.var_usuario = tk.StringVar(
            value=(self.conta_salva or {}).get("usuario", "")
        )
        self.var_senha = tk.StringVar()
        self.var_url = tk.StringVar(
            value=(self.conta_salva or {}).get("url", EDOCS_URL)
        )
        self.var_mostrar = tk.BooleanVar(value=False)

        self.configure(bg=CARTAO)
        Quadro(self, bg=ACENTO, height=3).pack(fill="x", side="top")
        moldura = ttk.Frame(self, padding=18)
        moldura.pack(fill="both", expand=True)

        ttk.Label(
            moldura,
            text="Conta do portal Edocs",
            style="Secao.TLabel",
            font=(app.fonte, 13, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            moldura,
            text="Usada para baixar o XML do CT-e pelo número quando a SEFAZ não entrega.",
            style="Legenda.TLabel",
        ).pack(anchor="w", pady=(2, 12))

        ttk.Label(moldura, text="ENDEREÇO DO PORTAL", style="Legenda.TLabel").pack(
            anchor="w"
        )
        ttk.Entry(
            moldura, textvariable=self.var_url, width=52, style="Campo.TEntry"
        ).pack(fill="x", pady=(3, 0))

        ttk.Label(moldura, text="USUÁRIO", style="Legenda.TLabel").pack(
            anchor="w", pady=(12, 0)
        )
        self.entrada_usuario = ttk.Entry(
            moldura, textvariable=self.var_usuario, width=32, style="Campo.TEntry"
        )
        self.entrada_usuario.pack(anchor="w", pady=(3, 0))

        ttk.Label(moldura, text="SENHA", style="Legenda.TLabel").pack(
            anchor="w", pady=(12, 0)
        )
        frame_senha = ttk.Frame(moldura)
        frame_senha.pack(fill="x", pady=(3, 0))
        self.entrada_senha = ttk.Entry(
            frame_senha,
            textvariable=self.var_senha,
            show="*",
            width=32,
            style="Campo.TEntry",
        )
        self.entrada_senha.pack(side="left")
        ttkb.Checkbutton(
            frame_senha,
            text="Mostrar",
            variable=self.var_mostrar,
            bootstyle="primary",
            command=self._alternar_senha,
        ).pack(side="left", padx=(10, 0))

        nota = "A senha fica protegida pelo Windows (DPAPI), nunca em texto puro."
        if self.conta_salva:
            nota += " Em branco, mantém a senha já salva."
        ttk.Label(moldura, text=nota, style="Legenda.TLabel").pack(
            anchor="w", pady=(10, 0)
        )

        botoes = ttk.Frame(moldura)
        botoes.pack(fill="x", pady=(16, 0))
        ttkb.Button(
            botoes,
            text="Cancelar",
            bootstyle="secondary",
            command=self.destroy,
        ).pack(side="right")
        ttk.Button(
            botoes,
            text="Testar e salvar",
            style="Acao.TButton",
            command=self._salvar,
        ).pack(side="right", padx=(0, 8))
        if self.conta_salva:
            ttkb.Button(
                botoes,
                text="Remover conta salva",
                bootstyle="danger-outline",
                command=self._remover,
            ).pack(side="left")

        self.bind("<Return>", lambda _evento: self._salvar())
        self.bind("<Escape>", lambda _evento: self.destroy())
        self.entrada_usuario.focus_set()

        self.update_idletasks()
        largura = self.winfo_width()
        altura = self.winfo_height()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - largura) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - altura) // 3)
        self.geometry(f"+{x}+{y}")

    def _alternar_senha(self) -> None:
        self.entrada_senha.configure(show="" if self.var_mostrar.get() else "*")

    def _salvar(self) -> None:
        usuario = self.var_usuario.get().strip()
        url = self.var_url.get().strip() or EDOCS_URL
        senha = self.var_senha.get() or (
            (self.conta_salva or {}).get("senha") or ""
        )
        if not usuario:
            messagebox.showwarning("Aviso", "Informe o usuário do Edocs.", parent=self)
            return
        if not senha:
            messagebox.showwarning("Aviso", "Informe a senha do Edocs.", parent=self)
            self.entrada_senha.focus_set()
            return

        self.config(cursor="watch")
        self.update_idletasks()
        try:
            with PortalEdocs(
                {"url": url, "usuario": usuario, "senha": senha}
            ) as portal:
                empresa = portal.empresa
        except Exception as erro:
            messagebox.showerror("Edocs", str(erro), parent=self)
            return
        finally:
            self.config(cursor="")

        try:
            salvar_conta(DADOS_DIR, usuario, senha, url)
        except Exception as erro:
            messagebox.showerror("Erro ao salvar", str(erro), parent=self)
            return

        self.destroy()
        self.app._log(f"Conta do portal Edocs salva: {usuario} | {empresa}")
        messagebox.showinfo(
            "Conta salva",
            f"Login confirmado no Edocs.\n\nEmpresa: {empresa}\n"
            "A senha ficou protegida pelo Windows.",
            parent=self.app.root,
        )

    def _remover(self) -> None:
        if not messagebox.askyesno(
            "Remover conta",
            "Remover a conta do Edocs salva neste computador?",
            parent=self,
        ):
            return
        try:
            remover_conta(DADOS_DIR)
        except OSError as erro:
            messagebox.showerror("Erro ao remover", str(erro), parent=self)
            return
        self.destroy()
        self.app._log("Conta do portal Edocs removida.")


_MUTEX_INSTANCIA = None


def _garantir_instancia_unica() -> bool:
    """Impede duas cópias do app mexerem no mesmo histórico e certificado."""
    global _MUTEX_INSTANCIA
    if os.name != "nt" or os.environ.get("GNRE_PERMITIR_MULTIPLAS") == "1":
        return True
    import ctypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
    kernel32.CreateMutexW.restype = ctypes.c_void_p
    kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
    identificador = kernel32.CreateMutexW(
        None, 0, "Local\\EmissorGNRE-Transreis"
    )
    if not identificador:
        return True
    if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
        kernel32.CloseHandle(identificador)
        return False
    _MUTEX_INSTANCIA = identificador
    return True


def main() -> None:
    # Sem isso o Windows estica a janela em telas com escala > 100% e o texto fica borrado.
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    # Identidade própria para a barra de tarefas usar o ícone do app,
    # e não o logo do pythonw.exe.
    try:
        import ctypes

        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "Eskimo.EmissorGNRE.2"
        )
    except Exception:
        pass
    try:
        _preparar_dados()
    except OSError as erro:
        from tkinter import messagebox

        messagebox.showerror(
            "Pasta de dados inacessível",
            "Não foi possível criar nem gravar na pasta de configuração "
            f"do programa.\n\nPasta: {DADOS_DIR}\n\n{erro}",
        )
        return
    if not _garantir_instancia_unica():
        from tkinter import messagebox

        messagebox.showinfo(
            "Emissor de Guias já está aberto",
            "O Emissor de Guias - TRANSREIS já está aberto neste computador.\n"
            "Use a janela que já está na tela.",
        )
        return
    try:
        limpar_sobras()
    except Exception:
        pass
    root = tk.Tk()
    AppGNRE(root)
    root.mainloop()


if __name__ == "__main__":
    main()
