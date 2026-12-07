"""
CRT_Assist - Plataforma Institucional de Workflow Assistivo (CRT-RJ) - v3.5

Aplicação desktop (PySide6) de apoio ao suporte técnico de TI: coleta
automática de inventário, execução assistida de rotinas de reparo,
diagnóstico avançado (incluindo bateria via powercfg e memória via mdsched),
auditoria obrigatória em log e emissão de relatório técnico final em PDF
timbrado.

Principais mudanças da v3.1 em relação à v3.0:
  * Resultado real de cada rotina (código de saída) em vez de "sucesso" fixo.
  * Estado da sessão em JSON (sessao_estado.json): tabela de diagnóstico, workflow
    e PDF derivam dele, não de busca de texto no log.
  * ID de atendimento único por sessão; reset arquiva a sessão antes de limpar.
  * Rotinas definidas como dados (ROTINAS): UI, log, diagnóstico e PDF usam a
    mesma fonte, e os comandos rodam sem shell.
  * Limpeza de temporários feita em Python (com contagem de arquivos/espaço).
  * Inventário coletado em thread (UI não trava); IP/MAC da interface ativa.
  * Temas por paleta única (sem registro manual de widgets).
  * Biblioteca Técnica com CRUD real (JSON), PDF com parecer dinâmico, memória
    no laudo, hash SHA-256 do log e fonte Segoe UI quando disponível.
"""
import ctypes
import getpass
import hashlib
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import traceback
from dataclasses import dataclass
from datetime import UTC, datetime
from string import Template
from typing import cast
from xml.sax.saxutils import escape as _esc

try:
    import winreg  # Registro do Windows (RunOnce)
except ImportError:  # desenvolvimento/lint fora do Windows
    winreg = None

import psutil
from pypdf import PdfReader, PdfWriter
from PySide6.QtCore import QByteArray, QSize, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QSpacerItem,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as reportlab_canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import limpeza
from progresso import Progresso, formatar_duracao

VERSAO_APP = "3.5"


def esc(texto):
    """Escapa texto dinâmico para uso seguro dentro de Paragraph (mini-HTML)."""
    return _esc(str(texto))


# =====================================================================
# CAMINHOS E CONSTANTES
# =====================================================================
def obter_diretorio_base():
    """Pasta do executável (PyInstaller) ou do script, independentemente do
    diretório de trabalho (atalho, RunOnce no boot etc.)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


DIRETORIO_BASE = obter_diretorio_base()


def obter_caminho_recurso(nome_arquivo):
    """Recurso estático: primeiro o que está EMBUTIDO no executável (PyInstaller
    --onefile extrai para sys._MEIPASS); depois a pasta do exe/script."""
    for pasta in (getattr(sys, "_MEIPASS", None), DIRETORIO_BASE):
        if pasta:
            caminho = os.path.join(pasta, nome_arquivo)
            if os.path.exists(caminho):
                return caminho
    return os.path.join(DIRETORIO_BASE, nome_arquivo)


def localizar_arquivo_logo():
    """Logo embutido no executável; tolera variações de nome na pasta do exe."""
    embutido = obter_caminho_recurso("logo_crtrj.png")
    if os.path.exists(embutido):
        return embutido
    try:
        for nome in os.listdir(DIRETORIO_BASE):
            baixo = nome.lower()
            if baixo.endswith(".png") and ("logo" in baixo or "crt" in baixo):
                return os.path.join(DIRETORIO_BASE, nome)
    except OSError:
        pass
    return None


def _pasta_gravavel(pasta):
    try:
        os.makedirs(pasta, exist_ok=True)
        teste = os.path.join(pasta, ".crt_teste_escrita")
        with open(teste, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(teste)
        return True
    except OSError:
        return False


def obter_pasta_documentos():
    """Pasta 'Documentos' real do usuário (respeita redirecionamento p/ OneDrive/GPO)."""
    try:
        caminho = ctypes.c_wchar_p()
        # FOLDERID_Documents = {FDD39AD0-238F-46AF-ADB4-6C85480369C7}
        guid = (ctypes.c_byte * 16)(*bytes.fromhex("d09ad3fd8f23af46adb46c85480369c7"))
        if ctypes.windll.shell32.SHGetKnownFolderPath(guid, 0, None, ctypes.byref(caminho)) == 0:
            resultado = caminho.value
            ctypes.windll.ole32.CoTaskMemFree(caminho)
            if resultado:
                return resultado
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Documents")


# Pasta institucional em Documentos, onde ficam os relatórios emitidos.
PASTA_DOCUMENTOS_CRT = os.path.join(obter_pasta_documentos(), "CRT_Assist")
PASTA_RELATORIOS_EMITIDOS = os.path.join(PASTA_DOCUMENTOS_CRT, "Relatorios")

# Dados de trabalho: uma única pasta ao lado do executável (portátil no pendrive).
# Se o local for somente leitura, usa Documentos\CRT_Assist\Dados.
_PASTA_DADOS_PORTATIL = os.path.join(DIRETORIO_BASE, "CRT_Assist_Dados")
_PASTA_DADOS_LOCAL = os.path.join(PASTA_DOCUMENTOS_CRT, "Dados")

# Cópia protegida usada apenas na continuidade pós-reboot (ver preparar_copia_protegida).
PASTA_CONTINUIDADE = os.path.join(os.environ.get("ProgramW6432") or os.environ.get("ProgramFiles", r"C:\Program Files"),
                                  "CRT_Assist_Continuidade")
EXECUTANDO_DA_COPIA_PROTEGIDA = os.path.normcase(DIRETORIO_BASE) == os.path.normcase(PASTA_CONTINUIDADE)


def _valor_argumento(nome):
    if nome in sys.argv:
        i = sys.argv.index(nome)
        if i + 1 < len(sys.argv):
            return sys.argv[i + 1]
    return None


# No pós-reboot a cópia protegida recebe --dados com a pasta de trabalho original (pendrive).
_DADOS_ARGUMENTO = _valor_argumento("--dados")
PENDRIVE_AUSENTE_NO_POS_REBOOT = bool(_DADOS_ARGUMENTO) and not os.path.isdir(_DADOS_ARGUMENTO)
if _DADOS_ARGUMENTO and os.path.isdir(_DADOS_ARGUMENTO):
    PASTA_DADOS = os.path.abspath(_DADOS_ARGUMENTO)
elif EXECUTANDO_DA_COPIA_PROTEGIDA:
    PASTA_DADOS = _PASTA_DADOS_LOCAL  # nunca grava dados dentro de Program Files
else:
    PASTA_DADOS = _PASTA_DADOS_PORTATIL if _pasta_gravavel(_PASTA_DADOS_PORTATIL) else _PASTA_DADOS_LOCAL

PASTA_SESSAO = os.path.join(PASTA_DADOS, "Sessao_Atendimento")
PASTA_HISTORICO = os.path.join(PASTA_DADOS, "Historico_Sessoes")
ARQUIVO_CONTADOR_ATENDIMENTOS = os.path.join(PASTA_DADOS, "contador_atendimentos.json")
ARQUIVO_CONTADOR_ESPELHO = os.path.join(PASTA_DOCUMENTOS_CRT, "contador_atendimentos.json")
ARQUIVO_PRE_DIAG = os.path.join(PASTA_SESSAO, "diagnostico_previo.json")
ARQUIVO_LOG_AUDITORIA = os.path.join(PASTA_SESSAO, "auditoria_sistema.log")
ARQUIVO_ESTADO = os.path.join(PASTA_SESSAO, "sessao_estado.json")
ARQUIVO_PDF_FINAL = os.path.join(PASTA_SESSAO, "relatorio_evidencia.pdf")
ARQUIVO_BATERIA_HTML = os.path.join(PASTA_SESSAO, "battery_report.html")
ARQUIVO_BATERIA_JSON = os.path.join(PASTA_SESSAO, "bateria_status.json")
ARQUIVO_MEMORIA_JSON = os.path.join(PASTA_SESSAO, "memoria_status.json")
ARQUIVO_TIMBRADO_BASE = obter_caminho_recurso("PAPEL TIMBRADO ATUALIZADO_09_2025.pdf")  # embutido no exe
ARQUIVO_BIBLIOTECA = os.path.join(PASTA_DADOS, "biblioteca_pops.json")  # persiste entre sessões

# Evita que janelas de console pisquem a cada subprocess no Windows.
SEM_JANELA_CONSOLE = getattr(subprocess, "CREATE_NO_WINDOW", 0)


# =====================================================================
# SEGURANÇA: EXECUTÁVEIS DO SISTEMA POR CAMINHO ABSOLUTO
# =====================================================================
# Chamar "chkdsk" só pelo nome faz o Windows procurar PRIMEIRO na pasta do
# próprio programa (o pendrive) e na pasta atual. Um chkdsk.exe falso gravado
# no pendrive por uma máquina infectada rodaria como administrador. Por isso
# todo utilitário é resolvido para o caminho real em System32.
def _pasta_system32():
    try:
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.kernel32.GetSystemDirectoryW(buf, 260):
            return buf.value
    except Exception:
        pass
    return r"C:\Windows\System32"


PASTA_SYSTEM32 = _pasta_system32()
_UTILITARIOS_SISTEMA = {
    "ipconfig": "ipconfig.exe", "netsh": "netsh.exe", "sfc": "sfc.exe", "dism": "dism.exe",
    "chkdsk": "chkdsk.exe", "powercfg": "powercfg.exe", "shutdown": "shutdown.exe",
    "mdsched": "mdsched.exe", "explorer": os.path.join("..", "explorer.exe"),
    "powershell": os.path.join("WindowsPowerShell", "v1.0", "powershell.exe"),
    "icacls": "icacls.exe",
}


def caminho_utilitario(nome):
    """Caminho absoluto e verificado de um utilitário do Windows."""
    if nome == "winget":
        return localizar_winget()
    relativo = _UTILITARIOS_SISTEMA.get(nome.lower())
    if not relativo:
        raise FileNotFoundError(f"Utilitário não autorizado: {nome}")
    caminho = os.path.normpath(os.path.join(PASTA_SYSTEM32, relativo))
    if not os.path.isfile(caminho):
        raise FileNotFoundError(f"Utilitário do sistema não encontrado: {caminho}")
    return caminho


_CACHE_WINGET = []


def localizar_winget():
    """winget.exe real do pacote Microsoft.DesktopAppInstaller (em Program Files\\WindowsApps,
    pasta protegida), e NÃO o atalho em %LOCALAPPDATA%, que o usuário comum pode substituir."""
    if _CACHE_WINGET:
        return _CACHE_WINGET[0]
    r = subprocess.run(
        [caminho_utilitario("powershell"), "-NoProfile", "-NonInteractive", "-Command",
         ("(Get-AppxPackage -Name Microsoft.DesktopAppInstaller | Sort-Object Version -Descending | "
          "Select-Object -First 1).InstallLocation")],
        capture_output=True, text=True, timeout=20, creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32, check=False)
    pasta = (r.stdout or "").strip()
    raiz_protegida = os.path.normcase(os.path.join(os.environ.get("ProgramW6432") or
                                                   os.environ.get("ProgramFiles", r"C:\Program Files"),
                                                   "WindowsApps"))
    caminho = os.path.join(pasta, "winget.exe") if pasta else ""
    if not caminho or not os.path.normcase(caminho).startswith(raiz_protegida + os.sep) \
            or not os.path.isfile(caminho):
        raise FileNotFoundError("O WinGet (Instalador de Aplicativo) não está instalado em local "
                                "protegido nesta estação; a atualização foi bloqueada por segurança.")
    _CACHE_WINGET.append(caminho)
    return caminho


def montar_argv(comando):
    """'chkdsk c: /f' -> ['C:\\Windows\\System32\\chkdsk.exe', 'c:', '/f']"""
    partes = comando.split()
    return [caminho_utilitario(partes[0])] + partes[1:]

# Referência interna (não é especificação de fabricante) de uso intenso de bateria.
LIMITE_CICLOS_BATERIA_DESGASTADA = 1000

CHAVE_RUNONCE = "CRT_Assist_Continuity"
CAMINHO_RUNONCE = r"Software\Microsoft\Windows\CurrentVersion\RunOnce"


# =====================================================================
# UTILITÁRIOS GERAIS (JSON, LOG, SESSÃO)
# =====================================================================
def _stderr(msg):
    # Com pythonw.exe / --noconsole, sys.stderr é None.
    if sys.stderr:
        try:
            print(f"[CRT_Assist] {msg}", file=sys.stderr)
        except Exception:
            pass


def inicializar_pasta_sig():
    try:
        os.makedirs(PASTA_SESSAO, exist_ok=True)
    except OSError as e:
        _stderr(f"Não foi possível criar a pasta de sessão: {e}")


def _ler_json(caminho, padrao=None):
    if not os.path.exists(caminho):
        return padrao
    try:
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError) as e:
        _stderr(f"Falha ao ler {caminho}: {e}")
        return padrao


def _escrever_json(caminho, dados):
    try:
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=4, ensure_ascii=False)
        return True
    except OSError as e:
        _stderr(f"Falha ao gravar {caminho}: {e}")
        return False


# Trilha de auditoria encadeada: cada linha termina com " #<selo>", em que
# selo = SHA-256(selo_anterior + texto_da_linha)[:16]. Alterar, inserir ou apagar
# qualquer linha quebra todos os selos seguintes. O selo final é gravado no PDF e
# no dados_atendimento.json exportado (fora do pendrive), o que torna a adulteração
# posterior detectável.
_SELO_INICIAL = "0" * 16
_RE_SELO = re.compile(r"^(.*) #([0-9a-f]{16})$")
_TRAVA_LOG = threading.Lock()


def _calcular_selo(anterior, texto):
    return hashlib.sha256((anterior + "|" + texto).encode("utf-8")).hexdigest()[:16]


def _ultimo_selo(conteudo):
    for linha in reversed(conteudo.splitlines()):
        m = _RE_SELO.match(linha)
        if m:
            return m.group(2)
    return _SELO_INICIAL


def registrar_log(mensagem):
    """Acrescenta uma linha datada e selada ao log de auditoria da sessão."""
    inicializar_pasta_sig()
    texto = re.sub(r"[\r\n]+", " ⏎ ", str(mensagem))
    linha = f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] {texto}"
    with _TRAVA_LOG:
        try:
            selo = _calcular_selo(_ultimo_selo(ler_log_auditoria()), linha)
            with open(ARQUIVO_LOG_AUDITORIA, "a", encoding="utf-8") as f:
                f.write(f"{linha} #{selo}\n")
        except OSError as e:
            _stderr(f"FALHA NA AUDITORIA - log não gravado ({e}): {mensagem}")


def verificar_integridade_log(conteudo=None):
    """Recalcula a cadeia. Retorna dict com integra, registros, linha_divergente e selo_final."""
    conteudo = ler_log_auditoria() if conteudo is None else conteudo
    anterior, total, legado = _SELO_INICIAL, 0, 0
    for numero, linha in enumerate(conteudo.splitlines(), 1):
        if not linha.strip():
            continue
        m = _RE_SELO.match(linha)
        if not m and total == 0:
            legado += 1  # gravado por versão anterior à trilha selada (só no início do arquivo)
            continue
        if not m or _calcular_selo(anterior, m.group(1)) != m.group(2):
            return {"integra": False, "registros": total, "legado": legado,
                    "linha_divergente": numero, "selo_final": anterior}
        anterior, total = m.group(2), total + 1
    return {"integra": True, "registros": total, "legado": legado, "linha_divergente": None, "selo_final": anterior}


def descrever_integridade_log(resultado=None):
    r = resultado or verificar_integridade_log()
    if r["integra"]:
        extra = (f" ({r['legado']} registro(s) anterior(es) à trilha selada, sem selo)"
                 if r.get("legado") else "")
        return f"Íntegra — {r['registros']} registro(s) encadeado(s); selo final {r['selo_final']}{extra}"
    return (f"VIOLADA — a cadeia diverge na linha {r['linha_divergente']} "
            f"(registro alterado, inserido ou removido após a gravação)")


def ler_log_auditoria():
    try:
        with open(ARQUIVO_LOG_AUDITORIA, encoding="utf-8") as f:
            return f.read()
    except OSError:
        return ""


_PADRAO_ID_SESSAO = re.compile(r"^ATD-\d{4}-\d{4}-\d{6}-(\d{6})")


def _maior_contador_conhecido():
    """Maior número de atendimento já usado, considerando TODAS as fontes:
    contador do pendrive, espelho em Documentos desta máquina, relatórios
    emitidos e histórico arquivado. Assim a numeração nunca volta para trás
    ao trocar de máquina, de pendrive ou de cópia do executável."""
    maior = 0
    for arquivo in (ARQUIVO_CONTADOR_ATENDIMENTOS, ARQUIVO_CONTADOR_ESPELHO):
        valor = _ler_json(arquivo)
        if isinstance(valor, int) and valor > maior:
            maior = valor
    for pasta in (PASTA_RELATORIOS_EMITIDOS, PASTA_HISTORICO):
        try:
            nomes = os.listdir(pasta)
        except OSError:
            continue
        for nome in nomes:
            m = _PADRAO_ID_SESSAO.match(nome)
            if m:
                maior = max(maior, int(m.group(1)))
    return maior


def gerar_id_sessao():
    contador = _maior_contador_conhecido() + 1
    if not _escrever_json(ARQUIVO_CONTADOR_ATENDIMENTOS, contador):
        raise OSError("Não foi possível salvar o contador de atendimentos.")
    _escrever_json(ARQUIVO_CONTADOR_ESPELHO, contador)  # espelho na máquina (melhor esforço)

    timestamp = datetime.now().strftime("ATD-%Y-%m%d-%H%M%S")
    return f"{timestamp}-{contador:06d}"


def obter_estado():
    """Estado persistente da sessão: ID único + resultado de cada rotina.
    Sobrevive ao reboot (a pasta de sessão só é limpa no reset explícito)."""
    dados = _ler_json(ARQUIVO_ESTADO, {})
    if not isinstance(dados, dict):
        dados = {}
    alterado = False
    if "sessao_id" not in dados:
        dados["sessao_id"] = gerar_id_sessao()
        dados["criada_em"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        dados["host"] = socket.gethostname().upper()
        alterado = True
    if not isinstance(dados.get("rotinas"), dict):
        dados["rotinas"] = {}
        alterado = True
    if alterado:
        inicializar_pasta_sig()
        _escrever_json(ARQUIVO_ESTADO, dados)
    return dados


def arquivar_sessao_atual():
    """Copia a sessão para Historico_Sessoes/<ID>/ antes de qualquer limpeza."""
    estado = obter_estado()
    destino = os.path.join(PASTA_HISTORICO, estado["sessao_id"])
    try:
        if os.path.isdir(PASTA_SESSAO) and os.listdir(PASTA_SESSAO):
            shutil.copytree(PASTA_SESSAO, destino, dirs_exist_ok=True)
        return True
    except OSError as e:
        _stderr(f"Falha ao arquivar sessão: {e}")
        return False


def finalizar_e_resetar_sessao_local():
    """Arquiva e só então limpa a sessão. Se o arquivamento falhar, NÃO apaga."""
    if not arquivar_sessao_atual():
        return False
    try:
        for nome in os.listdir(PASTA_SESSAO):
            caminho = os.path.join(PASTA_SESSAO, nome)
            if os.path.isfile(caminho):
                os.remove(caminho)
        remover_abertura_pos_reboot()
        inicializar_pasta_sig()
        return True
    except OSError as e:
        _stderr(f"Falha ao limpar sessão: {e}")
        return False


DIAS_RETENCAO_HISTORICO = 90


def limpar_historico_antigo(dias=DIAS_RETENCAO_HISTORICO):
    """LGPD: o histórico no pendrive guarda hostname, usuário, IP e MAC. Sessões
    arquivadas há mais de `dias` são apagadas (a evidência oficial permanece em
    Documentos\\CRT_Assist\\Relatorios da estação atendida)."""
    limite = datetime.now().timestamp() - dias * 86400
    removidas = []
    try:
        nomes = os.listdir(PASTA_HISTORICO)
    except OSError:
        return []
    for nome in nomes:
        caminho = os.path.join(PASTA_HISTORICO, nome)
        try:
            if _PADRAO_ID_SESSAO.match(nome) and os.path.isdir(caminho) \
                    and not os.path.islink(caminho) and os.path.getmtime(caminho) < limite:
                shutil.rmtree(caminho)
                removidas.append(nome)
        except OSError as e:
            _stderr(f"Falha ao remover histórico antigo {nome}: {e}")
    if removidas:
        registrar_log(f"Retenção LGPD: {len(removidas)} sessão(ões) do histórico com mais de {dias} dias "
                      f"removida(s): {', '.join(removidas)}")
    return removidas


def marcar_relatorio_emitido(pasta_exportada):
    estado = obter_estado()
    estado["relatorio_emitido"] = True
    estado["relatorio_exportado_em"] = pasta_exportada
    _escrever_json(ARQUIVO_ESTADO, estado)


def motivo_para_novo_atendimento():
    """Ao abrir o app, decide se a sessão gravada deve ser encerrada:
    - foi aberta em OUTRA estação (pendrive levado a outra máquina);
    - o relatório final já foi emitido (atendimento concluído).
    Retorna o motivo (texto) ou None para continuar a sessão existente."""
    if not os.path.exists(ARQUIVO_ESTADO):
        return None
    estado = _ler_json(ARQUIVO_ESTADO, {})
    if not isinstance(estado, dict) or "sessao_id" not in estado:
        return None
    host_sessao = estado.get("host") or (_ler_json(ARQUIVO_PRE_DIAG, {}) or {}).get("hostname")
    host_atual = socket.gethostname().upper()
    if host_sessao and str(host_sessao).upper() != host_atual:
        return (f"a sessão {estado['sessao_id']} pertence à estação {host_sessao} "
                f"e o aplicativo foi aberto em {host_atual}")
    if estado.get("relatorio_emitido"):
        return f"o relatório final da sessão {estado['sessao_id']} já foi emitido"
    return None


def iniciar_novo_atendimento_se_necessario():
    """Arquiva a sessão concluída/de outra estação e abre a próxima numeração."""
    motivo = motivo_para_novo_atendimento()
    if not motivo:
        return None
    anterior = _ler_json(ARQUIVO_ESTADO, {}).get("sessao_id")
    registrar_log(f"Sessão encerrada automaticamente na abertura do aplicativo: {motivo}.")
    if not finalizar_e_resetar_sessao_local():
        return None
    novo = obter_estado()["sessao_id"]
    return f"Atendimento anterior ({anterior}) arquivado automaticamente: {motivo}. Novo atendimento: {novo}."


def usuario_e_administrador():
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def ocultar_janela_console():
    """Paliativo: o correto é distribuir com pythonw.exe ou PyInstaller --noconsole."""
    try:
        janela = ctypes.windll.kernel32.GetConsoleWindow()
        if janela:
            ctypes.windll.user32.ShowWindow(janela, 0)
    except Exception:
        pass


def resposta_afirmativa():
    """Letra de 'sim' do chkdsk conforme o idioma do Windows (S/Y)."""
    try:
        idioma = ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF
        return "S" if idioma == 0x16 else "Y"  # 0x16 = português
    except Exception:
        return "S"


def _parse_iso(texto):
    """fromisoformat tolerante (o PowerShell devolve 7 casas decimais e 'Z')."""
    texto = re.sub(r"(\.\d{6})\d+", r"\1", texto.replace("Z", "+00:00"))
    return datetime.fromisoformat(texto).astimezone(UTC)


# =====================================================================
# ROTINAS ASSISTIDAS (FONTE ÚNICA PARA UI, LOG, DIAGNÓSTICO E PDF)
# =====================================================================
@dataclass(frozen=True)
class Rotina:
    chave: str
    rotulo: str
    comando: str
    mensagem: str
    componente: str
    titulo_pdf: str
    cenario: str
    acao: str
    justificativa: str
    parecer_ok: str
    parecer_pendente: str
    parecer_agendado: str = ""
    painel: str = "atendimento"     # "atendimento" ou "reparos"
    estilo: str = "ActionBtn"
    codigos_ok: tuple[int, ...] = (0,)
    agenda_boot: bool = False       # sucesso significa "agendado para o boot"
    confirmar: bool = False         # envia "S/Y" ao stdin (pergunta do chkdsk)
    padrao_agendado: str | None = None

    def avaliar(self, codigo, saida):
        """Traduz código de saída (e texto) em 'ok' | 'agendado' | 'falha'."""
        if self.agenda_boot:
            if self.padrao_agendado and re.search(self.padrao_agendado, saida, re.IGNORECASE):
                return "agendado"
            return "agendado" if codigo in self.codigos_ok else "falha"
        return "ok" if codigo in self.codigos_ok else "falha"


# winget devolve códigos específicos quando não há nada a atualizar.
_WINGET_OK = (0, -1978335189, 0x8A15002B)

ROTINAS = {r.chave: r for r in [
    Rotina(
        "dns", "🌐 ipconfig /flushdns (Cache Rede)", "ipconfig /flushdns",
        "Limpando cache DNS...", "Resolução de Nomes DNS",
        "Resolução de Nomes DNS",
        "Sobrecarga e latência no processamento de requisições de domínio devido a registros DNS obsoletos retidos localmente.",
        "Invocação assistida do comando {cmd} para purga imediata do cache.",
        "Descarta o cache lógico local, eliminando mapeamentos corrompidos ou inválidos e forçando o Windows a obter registros novos dos servidores DNS.",
        "Cache DNS limpo e restabelecido via flushdns.",
        "Cache possivelmente acumulado ou travado localmente. Recomenda-se executar flushdns."),
    Rotina(
        "winsock", "🔌 netsh winsock reset (Sockets)", "netsh winsock reset",
        "Resetando catálogo Winsock...", "Sockets de Link (Winsock)",
        "Reconfiguração do Catálogo Winsock",
        "Suspeita de corrupção no catálogo de sockets, causando falhas intermitentes de conectividade em nível de aplicação.",
        "Execução assistida do comando {cmd}.",
        "Restaura o catálogo Winsock ao estado padrão, corrigindo entradas deixadas por softwares de terceiros (VPNs, antivírus) na pilha de rede. A alteração só é efetivada após reiniciar.",
        "Catálogo Winsock resetado. Reinicialização necessária para efetivar.",
        "Não verificado nesta sessão. Execute o reset se houver falhas intermitentes de conexão."),
    Rotina(
        "sfc", "🛠️ sfc /scannow (Corrigir Arquivos OS)", "sfc /scannow",
        "Examinando e reparando arquivos protegidos do sistema (SFC)...", "Arquivos Protegidos do OS",
        "Reparo Estrutural de Arquivos OS (SFC)",
        "Suspeita de corrupção em bibliotecas (.dll) e arquivos críticos do núcleo do sistema operacional.",
        "Execução assíncrona da varredura e autorreparo {cmd}.",
        "Audita as assinaturas dos arquivos protegidos e substitui os íntegros a partir do cache nativo do Windows quando encontra inconsistência.",
        "Varredura SFC concluída pelo utilitário (consulte o log para o resultado detalhado).",
        "Requer verificação estrutural e reparo automático via SFC."),
    Rotina(
        "dism", "📦 dism /restorehealth (Corrigir Imagem)", "dism /online /cleanup-image /restorehealth",
        "Baixando metadados e restaurando a imagem OS...", "Repositório de Imagem OS",
        "Restauração de Imagem Base (DISM)",
        "Possível corrupção ou ausência de arquivos no repositório de componentes (WinSxS), impedindo correções automáticas simples.",
        "Execução do utilitário {cmd} com privilégios administrativos.",
        "Verifica os manifestos do repositório de componentes e baixa, via Windows Update, os arquivos íntegros para substituir os afetados.",
        "Imagem do sistema restaurada e sincronizada.",
        "Não verificado nesta sessão. Execute o DISM caso o SFC aponte arquivos irreparáveis."),
    Rotina(
        "chkdsk", "💾 chkdsk /f /r /x (Agendar no Boot)", "chkdsk c: /f /r /x",
        "Agendando varredura do volume para o próximo boot...", "Setores de Disco Rígido",
        "Verificação Lógica de Setores de Disco (CHKDSK)",
        "Inconsistências nas tabelas de alocação NTFS e possível presença de setores defeituosos no volume C:.",
        "Agendamento assistido com os parâmetros {cmd}.",
        "O CHKDSK exige acesso exclusivo: /f corrige falhas lógicas, /r localiza setores defeituosos e /x força a desmontagem do volume. A varredura profunda ocorre na próxima inicialização.",
        "Varredura lógica NTFS concluída e confirmada após o boot.",
        "Varredura lógica de blocos pendente. Aguardando execução do chkdsk.",
        parecer_agendado="Varredura de blocos NTFS agendada para a próxima inicialização.",
        codigos_ok=(0, 1, 3), agenda_boot=True, confirmar=True,
        padrao_agendado=r"pr[oó]xima\s+(vez|reinicializa)|next\s+time\s+the\s+system\s+restarts"),
    Rotina(
        "temp", "⚡ Limpeza do Sistema (Temporários, Update e Caches)", "limpeza do sistema por categorias",
        "Limpando temporários, caches de atualização e relatórios de erro...", "Limpeza do Sistema",
        "Limpeza do Sistema por Categorias",
        "Acúmulo de arquivos temporários, caches de atualização e relatórios de erro ocupando espaço em disco e podendo degradar o desempenho da estação.",
        "Análise prévia do espaço recuperável e {cmd}, nas categorias conferidas e selecionadas pelo técnico (detalhamento abaixo). Arquivos em uso e com menos de 24 horas são preservados; a pasta Prefetch não é tocada por ser usada pelo Windows para acelerar a inicialização.",
        "Remove apenas dados descartáveis gerados pelo sistema e por aplicações, liberando espaço sem impacto em documentos do usuário. A limpeza atinge o perfil do usuário logado na estação, mesmo quando o técnico autoriza a execução com outra conta.",
        "Limpeza do sistema concluída (detalhamento por categoria no relatório).",
        "Limpeza do sistema não executada nesta sessão.",
        painel="reparos", estilo="BtnAzul"),
    Rotina(
        "arp", "⚡ Otimizar Tabelas de Roteamento IP Local", "netsh interface ip delete arpcache",
        "Expurgando tabelas ARP e reconfigurando gateway...", "Tabela ARP / Gateway",
        "Otimização de Tabelas de Roteamento IP (ARP)",
        "Tabelas ARP desatualizadas associadas a instabilidade na comunicação com o gateway.",
        "Execução assistida do comando {cmd}.",
        "Expurga as entradas de resolução MAC/IP da rede local, forçando nova resolução ARP e eliminando entradas obsoletas.",
        "Tabelas ARP limpas; cache de gateway restabelecido.",
        "Limpeza de ARP não executada nesta sessão.",
        painel="reparos", estilo="BtnVerde"),
    Rotina(
        "winget", "⚡ winget upgrade --all (Atualizar Softwares)",
        "winget upgrade --all --accept-source-agreements --accept-package-agreements --disable-interactivity",
        "Invocando o gerenciador de pacotes do Windows para atualização em massa...", "Atualização de Softwares",
        "Atualização de Softwares de Terceiros (WinGet)",
        "Aplicativos desatualizados na estação, com potenciais brechas de segurança e incompatibilidades.",
        "Listagem prévia das atualizações disponíveis, conferida e confirmada pelo técnico, seguida da execução do gerenciador {cmd}.",
        "Compara as versões locais com as fontes oficiais, baixando e instalando as atualizações de forma centralizada. A lista de pacotes foi apresentada ao técnico e registrada na auditoria antes da instalação, em conformidade com as diretrizes de governança de TI.",
        "Atualização de softwares concluída (ou sem pendências).",
        "Atualização de softwares não executada nesta sessão.",
        painel="reparos", estilo="BtnRoxo", codigos_ok=_WINGET_OK),
]}

STATUS_ROTULO = {
    None: "📊 Não Verificado",
    "ok": "🟢 Executado com Sucesso",
    "falha": "🔴 Falhou",
    "agendado": "⏳ Agendado para o Boot",
    "verificado": "🟢 Verificado Após o Boot",
}
STATUS_TEXTO_PDF = {
    "ok": "Concluída com sucesso", "falha": "Falhou", "agendado": "Agendada para o próximo boot",
    "verificado": "Concluída e verificada após o boot",
}


def salvar_resultado_limpeza(resultado):
    """Persiste o detalhamento da limpeza na sessão (PDF/JSON) e registra cada categoria na auditoria."""
    estado = obter_estado()
    estado["limpeza"] = resultado
    _escrever_json(ARQUIVO_ESTADO, estado)
    for chave, r in resultado.get("categorias", {}).items():
        titulo = limpeza.CATEGORIAS_POR_CHAVE[chave].titulo if chave in limpeza.CATEGORIAS_POR_CHAVE else chave
        if r["status"] == "falha":
            registrar_log(f"Limpeza — {titulo}: FALHA ({r.get('nota')})")
        else:
            registrar_log(f"Limpeza — {titulo}: {limpeza.formatar_bytes(r['liberado'])} liberados, "
                          f"{r['removidos']} removido(s), {r['em_uso']} em uso, {r['recentes']} recente(s) "
                          f"preservado(s), {r['links_ignorados']} link(s) ignorado(s)")
    registrar_log(f"Limpeza do sistema: total liberado {limpeza.formatar_bytes(resultado.get('total_liberado'))}; "
                  f"espaço livre antes {limpeza.formatar_bytes(resultado.get('livre_antes'))}, "
                  f"depois {limpeza.formatar_bytes(resultado.get('livre_depois'))}.")


def registrar_resultado_rotina(chave, status, codigo=None):
    """Atualiza o estado da sessão e grava o marcador correspondente no log."""
    estado = obter_estado()
    estado["rotinas"][chave] = {
        "status": status, "codigo": codigo, "em": datetime.now(UTC).isoformat(),
    }
    estado["relatorio_emitido"] = False  # nova ação após o relatório: atendimento ainda aberto
    _escrever_json(ARQUIVO_ESTADO, estado)
    cmd = ROTINAS[chave].comando
    registrar_log({
        "ok": f"Sucesso na conclusão da etapa: '{cmd}'",
        "falha": f"Falha (código {codigo}) na etapa: '{cmd}'",
        "agendado": f"Etapa agendada para o próximo boot: '{cmd}'",
        "verificado": f"Etapa verificada após o reboot: '{cmd}'",
    }[status])


# =====================================================================
# CONTINUIDADE PÓS-REBOOT (RunOnce)
# =====================================================================
def _sha256_arquivo(caminho):
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


def preparar_copia_protegida():
    """Copia o executável para Program Files (só administradores gravam ali) e
    confere o hash. O RunOnce aponta para essa cópia, e não para o pendrive: se
    o pendrive fosse retirado e outro dispositivo assumisse a mesma letra, o que
    estivesse naquele caminho seria executado no login."""
    os.makedirs(PASTA_CONTINUIDADE, exist_ok=True)
    destino = os.path.join(PASTA_CONTINUIDADE, "CRT_Assist.exe")
    origem = os.path.abspath(sys.executable)
    if os.path.normcase(origem) != os.path.normcase(destino):
        shutil.copy2(origem, destino)
    if _sha256_arquivo(origem) != _sha256_arquivo(destino):
        raise OSError("A cópia protegida do executável não confere com o original.")
    return destino


def agendar_remocao_copia_protegida():
    """Executando a partir da cópia: agenda sua remoção para o próximo boot
    (MoveFileEx com MOVEFILE_DELAY_UNTIL_REBOOT, exige administrador)."""
    try:
        exe = os.path.join(PASTA_CONTINUIDADE, "CRT_Assist.exe")
        ctypes.windll.kernel32.MoveFileExW(exe, None, 4)
        ctypes.windll.kernel32.MoveFileExW(PASTA_CONTINUIDADE, None, 4)
    except Exception as e:
        _stderr(f"Falha ao agendar remoção da cópia de continuidade: {e}")


def remover_copia_protegida_residual():
    """Abertura normal (fora do pós-reboot): apaga a cópia que sobrou de um reboot."""
    if os.path.isdir(PASTA_CONTINUIDADE) and \
            os.path.normcase(DIRETORIO_BASE) != os.path.normcase(PASTA_CONTINUIDADE):
        shutil.rmtree(PASTA_CONTINUIDADE, ignore_errors=True)


def registrar_abertura_pos_reboot():
    """Registra o app no RunOnce do usuário (roda na próxima entrada e pede UAC)."""
    if winreg is None:
        return False
    try:
        caminho = os.path.abspath(sys.argv[0])
        if caminho.endswith(".py"):
            comando = subprocess.list2cmdline([sys.executable, caminho, "--post-reboot", "--dados", PASTA_DADOS])
        else:
            copia = preparar_copia_protegida()
            comando = subprocess.list2cmdline([copia, "--post-reboot", "--dados", PASTA_DADOS])
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, CAMINHO_RUNONCE, 0, winreg.KEY_SET_VALUE) as chave:
            winreg.SetValueEx(chave, CHAVE_RUNONCE, 0, winreg.REG_SZ, comando)
        return True
    except OSError as e:
        _stderr(f"Falha ao registrar RunOnce: {e}")
        return False


def remover_abertura_pos_reboot():
    if winreg is None:
        return
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, CAMINHO_RUNONCE, 0, winreg.KEY_SET_VALUE) as chave:
            winreg.DeleteValue(chave, CHAVE_RUNONCE)
    except OSError:
        pass  # chave inexistente: nada a remover


def agendar_abertura_pos_reboot():
    if not registrar_abertura_pos_reboot():
        return False
    registrar_log("Reboot assistido acionado e agendado.")
    try:
        subprocess.Popen([caminho_utilitario("shutdown"), "/r", "/t", "5", "/f"],
                         creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32)
        return True
    except OSError as e:
        _stderr(f"Falha ao agendar shutdown: {e}")
        return False


def _consultar_evento_powershell(filtro):
    """Retorna o evento mais recente do filtro como dict (data_hora, id, mensagem) ou None."""
    comando_ps = (
        f"$e = Get-WinEvent -FilterHashtable @{{{filtro}}} -MaxEvents 1 -ErrorAction SilentlyContinue; "
        "if ($e) { [pscustomobject]@{ id=$e.Id; data_hora=$e.TimeCreated.ToUniversalTime().ToString('o'); "
        "mensagem=$e.Message } | ConvertTo-Json -Compress }"
    )
    try:
        r = subprocess.run([caminho_utilitario("powershell"), "-NoProfile", "-NonInteractive", "-Command", comando_ps],
                           capture_output=True, text=True, timeout=15, creationflags=SEM_JANELA_CONSOLE,
                           cwd=PASTA_SYSTEM32, check=False)
        if r.returncode != 0 or not r.stdout.strip():
            return None
        return json.loads(r.stdout)
    except Exception:
        return None


def consultar_resultado_chkdsk_windows(agendado_em_iso):
    """Evento 1001 do Wininit (resultado do chkdsk no boot), posterior ao agendamento."""
    evento = _consultar_evento_powershell("LogName='Application'; ProviderName='Microsoft-Windows-Wininit'; Id=1001")
    if not evento:
        return None
    try:
        if agendado_em_iso and _parse_iso(evento["data_hora"]) < _parse_iso(agendado_em_iso):
            return None
    except ValueError:
        return None
    return evento


# =====================================================================
# DIAGNÓSTICO DE MEMÓRIA (mdsched)
# =====================================================================
def carregar_status_memoria():
    dados = _ler_json(ARQUIVO_MEMORIA_JSON, {})
    return dados if isinstance(dados, dict) else {}


def salvar_status_memoria(dados):
    inicializar_pasta_sig()
    return _escrever_json(ARQUIVO_MEMORIA_JSON, dados)


def consultar_resultado_memoria_windows(solicitado_em):
    evento = _consultar_evento_powershell(
        "LogName='System'; ProviderName='Microsoft-Windows-MemoryDiagnostics-Results'")
    if not evento:
        return None
    try:
        if _parse_iso(evento["data_hora"]) < _parse_iso(solicitado_em):
            return None
        ident = int(evento["id"])
    except (ValueError, KeyError):
        return None
    status = {1201: "Sem erros detectados", 1202: "Erros de memória detectados"}.get(
        ident, f"Resultado registrado (evento {ident})")
    return {"status": status, "evento_id": ident, "evento_em": evento["data_hora"],
            "mensagem": evento.get("mensagem", "")}


def verificar_status_memoria_pos_boot():
    dados = carregar_status_memoria()
    if not dados.get("pendente") or not dados.get("solicitado_em"):
        return None
    boot_solicitado = dados.get("boot_time")
    if boot_solicitado is not None and psutil.boot_time() <= float(boot_solicitado):
        registrar_abertura_pos_reboot()
        return {"aguardando_reinicio": True}

    resultado = consultar_resultado_memoria_windows(dados["solicitado_em"])
    if resultado:
        dados.update(resultado)
        dados["pendente"] = False
        salvar_status_memoria(dados)
        registrar_log(f"Diagnóstico de memória concluído: {resultado['status']} (evento {resultado['evento_id']}).")
        return resultado

    remover_abertura_pos_reboot()
    dados["pendente"] = False
    dados["status"] = ("Resultado não localizado no histórico do Windows. "
                       "Teste não confirmado; inicie uma nova verificação pelo CRT_Assist.")
    salvar_status_memoria(dados)
    registrar_log("Diagnóstico de memória sem evento de resultado; acompanhamento automático encerrado.")
    return {"resultado_indisponivel": True, "status": dados["status"]}


# =====================================================================
# INVENTÁRIO (REDE, HYPER-V)
# =====================================================================
def obter_interface_ativa():
    """IP, MAC e nome da interface ativa (a que sai para a rota padrão ou a
    primeira interface 'up' com IPv4 válido), sem depender de internet."""
    ip_rota = None
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.settimeout(1)
            s.connect(("8.8.8.8", 80))  # UDP: nenhum pacote é enviado, só resolve a rota
            ip_rota = s.getsockname()[0]
    except OSError:
        pass

    resultado = {"ip": ip_rota or "127.0.0.1", "mac": "00:00:00:00:00:00", "interface": None}
    try:
        enderecos, stats = psutil.net_if_addrs(), psutil.net_if_stats()
        candidatos = []
        for nome, lista in enderecos.items():
            if nome in stats and not stats[nome].isup:
                continue
            mac = next((a.address.replace("-", ":").upper() for a in lista if a.family == psutil.AF_LINK), None)
            for a in lista:
                if a.family == socket.AF_INET and not a.address.startswith(("127.", "169.254.")):
                    candidatos.append((nome, a.address, mac))
        escolhido = next((c for c in candidatos if c[1] == ip_rota), None) or (candidatos[0] if candidatos else None)
        if escolhido:
            resultado.update(interface=escolhido[0], ip=escolhido[1], mac=escolhido[2] or resultado["mac"])
    except Exception as e:
        _stderr(f"Falha ao inspecionar interfaces: {e}")
    return resultado


def classificar_tipo_rede(nome_interface):
    if not nome_interface:
        return "Não Identificado"
    n = nome_interface.lower()
    if any(t in n for t in ("wi-fi", "wifi", "wlan", "wireless")):
        return "Wi-Fi (Sem fio)"
    if any(t in n for t in ("ethernet", "local", "lan")):
        return "Rede Cabeada (Ethernet)"
    return f"Outro ({nome_interface})"


def verificar_hyperv_seguro():
    try:
        r = subprocess.run(
            [caminho_utilitario("powershell"), "-NoProfile", "-NonInteractive", "-Command",
             "(Get-Service -Name vmms -ErrorAction SilentlyContinue).Status"],
            capture_output=True, text=True, timeout=8, creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32, check=False)
        saida = r.stdout.strip()
        if saida == "Running":
            return "Instalado e Ativo"
        if saida:
            return f"Instalado, serviço {saida}"
        return "Não instalado"
    except Exception:
        return "Não foi possível consultar"


def coletar_inventario():
    rede = obter_interface_ativa()
    return {
        "sessao_id": obter_estado()["sessao_id"],
        "data_hora": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "hostname": socket.gethostname().upper(),
        "usuario": getpass.getuser().upper(),
        "ip_local": rede["ip"],
        "mac_address": rede["mac"],
        "interface": rede["interface"],
        "tipo_conexao": classificar_tipo_rede(rede["interface"]),
        "hyperv": verificar_hyperv_seguro(),
    }


# =====================================================================
# DIAGNÓSTICO DE BATERIA (powercfg /batteryreport)
# =====================================================================
def _extrair_inteiro(texto_valor):
    try:
        return int(re.sub(r"[^\d]", "", texto_valor))
    except (ValueError, TypeError):
        return None


def executar_relatorio_bateria_powercfg():
    """Gera battery_report.html. Retorna (sucesso, mensagem_erro)."""
    inicializar_pasta_sig()
    saida = os.path.abspath(ARQUIVO_BATERIA_HTML)
    try:
        r = subprocess.run([caminho_utilitario("powercfg"), "/batteryreport", "/output", saida], capture_output=True, cwd=PASTA_SYSTEM32,
                           text=True, timeout=30, creationflags=SEM_JANELA_CONSOLE, check=False)
    except FileNotFoundError:
        return False, ("O utilitário nativo 'powercfg.exe' não foi encontrado em System32 desta estação.")
    except subprocess.TimeoutExpired:
        return False, "O comando powercfg excedeu o tempo limite de 30 segundos."
    except Exception as e:
        return False, str(e)
    if os.path.exists(saida):
        return True, None
    return False, (r.stderr or r.stdout or "").strip() or f"Falha desconhecida (código {r.returncode})."


def interpretar_relatorio_bateria():
    """Lê o battery_report.html e elabora o parecer em Português."""
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    res = {"verificado": False, "tem_bateria": False, "timestamp": agora,
           "capacidade_projeto_mwh": None, "capacidade_atual_mwh": None, "saude_percentual": None,
           "ciclos": None, "narrativa": "O diagnóstico de bateria ainda não foi executado nesta sessão."}
    if not os.path.exists(ARQUIVO_BATERIA_HTML):
        return res
    try:
        with open(ARQUIVO_BATERIA_HTML, encoding="utf-8", errors="ignore") as f:
            bruto = f.read()
    except OSError as e:
        res["narrativa"] = (f"O powercfg foi executado, mas o battery_report.html não pôde ser lido "
                            f"(detalhe técnico: {e}). Recomenda-se repetir a verificação.")
        return res

    texto = re.sub(r"<[^<]+?>", " ", bruto)
    texto = re.sub(r"&nbsp;", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    res["trecho_bruto"] = texto[:4000]
    if not texto:
        res["narrativa"] = "O relatório de bateria foi gerado, mas veio vazio. Recomenda-se repetir a verificação."
        return res

    m_host = re.search(r"COMPUTER NAME\D{0,10}?([A-Za-z0-9_\-]+)", texto, re.IGNORECASE)
    m_modelo = re.search(r"SYSTEM PRODUCT NAME\s+(.+?)\s+BIOS\b", texto, re.IGNORECASE)
    m_papel = re.search(r"PLATFORM ROLE\s+(\w+)", texto, re.IGNORECASE)
    host = m_host.group(1) if m_host else None
    modelo = m_modelo.group(1).strip() if m_modelo else None
    papel = m_papel.group(1) if m_papel else None
    res.update(hostname_relatorio=host, modelo_maquina=modelo, papel_maquina=papel)
    partes = [p for p in (host, modelo) if p]
    identificacao = f" {' — '.join(partes)}" if partes else ""

    sem_bateria = re.search(
        r"no batter(?:y|ies)\s+(?:is|are)\s+currently\s+installed|nenhuma\s+bateria\s+.*instalada",
        texto, re.IGNORECASE)
    papel_pt = {"desktop": "desktop", "mobile": "notebook/móvel", "slate": "tablet"}.get((papel or "").lower(), papel)

    if sem_bateria:
        res["verificado"], res["tem_bateria"] = True, False
        maquina = f"a estação{identificacao}" if identificacao else "esta estação"
        if papel_pt:
            res["narrativa"] = (f"O relatório nativo do Windows confirma que {maquina} é classificada como "
                                f"\"{papel_pt}\" e não possui bateria instalada. O diagnóstico de saúde de bateria "
                                f"não se aplica a este ativo — comportamento esperado para desktops.")
        else:
            res["narrativa"] = (f"O relatório nativo do Windows confirma que {maquina} não possui bateria "
                                f"instalada. O diagnóstico não se aplica a este ativo.")
        return res

    if "battery" not in texto.lower() and "bateria" not in texto.lower():
        res["narrativa"] = ("O relatório gerado não corresponde ao formato esperado do powercfg /batteryreport. "
                            "Use \"Abrir Relatório Bruto\" para conferência manual.")
        return res

    res["tem_bateria"] = res["verificado"] = True
    m_secao = re.search(r"Installed batteries(.*?)(?:Recent usage|Battery usage|Usage history|Battery capacity history|$)",
                        texto, re.IGNORECASE | re.DOTALL)
    texto_busca = m_secao.group(1) if m_secao and m_secao.group(1).strip() else texto

    def buscar(rotulos):
        padrao = rf"(?:{'|'.join(rotulos)})\D{{0,60}}?([\d.,]+)\s*m?Wh"
        return re.search(padrao, texto_busca, re.IGNORECASE) or re.search(padrao, texto, re.IGNORECASE)

    p_proj = buscar(["DESIGN CAPACITY", "CAPACIDADE NOMINAL", "CAPACIDADE DE PROJETO"])
    p_atual = buscar(["FULL CHARGE CAPACITY", "CAPACIDADE TOTAL DE CARGA", "CAPACIDADE DE CARGA COMPLETA", "CAPACIDADE PLENA"])
    p_ciclos = (re.search(r"(?:CYCLE COUNT|CONTAGEM DE CICLOS)\D{0,60}?([\d.,]+)", texto_busca, re.IGNORECASE)
                or re.search(r"(?:CYCLE COUNT|CONTAGEM DE CICLOS)\D{0,60}?([\d.,]+)", texto, re.IGNORECASE))

    projeto = _extrair_inteiro(p_proj.group(1)) if p_proj else None
    atual = _extrair_inteiro(p_atual.group(1)) if p_atual else None
    ciclos = _extrair_inteiro(p_ciclos.group(1)) if p_ciclos else None
    res.update(capacidade_projeto_mwh=projeto, capacidade_atual_mwh=atual, ciclos=ciclos)

    if not projeto or not atual or projeto <= 0:
        res["narrativa"] = ("O relatório foi gerado, mas não foi possível localizar os campos de capacidade de projeto "
                            "(Design Capacity) e capacidade plena atual (Full Charge Capacity). Use \"Abrir Relatório "
                            "Bruto\" para conferir os rótulos desta instalação do Windows.")
        return res

    saude = round(atual / projeto * 100, 1)
    excessivos = ciclos is not None and ciclos > LIMITE_CICLOS_BATERIA_DESGASTADA
    res["saude_percentual"], res["ciclos_acima_referencia"] = saude, excessivos

    if saude >= 90:
        parecer = "condição excelente, com desgaste mínimo em relação à capacidade original de fábrica"
    elif saude >= 80:
        parecer = "boa condição de uso, com desgaste leve e dentro do esperado"
    elif saude >= 60:
        parecer = "desgaste moderado, recomendando-se monitoramento periódico da autonomia"
    else:
        parecer = "desgaste acentuado, recomendando-se avaliação técnica para eventual substituição"

    if ciclos is None:
        trecho = ""
    elif excessivos:
        trecho = (f" O relatório registrou {ciclos} ciclos de carga, acima da referência interna de "
                  f"{LIMITE_CICLOS_BATERIA_DESGASTADA} — isoladamente, indicativo de uso intenso.")
    else:
        trecho = f" O relatório registrou {ciclos} ciclos de carga, dentro da referência interna adotada."

    res["narrativa"] = (f"A bateria apresenta capacidade de projeto de {projeto} mWh e capacidade plena atual de "
                        f"{atual} mWh, resultando em {saude}% de saúde residual. Este resultado caracteriza "
                        f"{parecer}.{trecho} Verificação realizada em {agora}, com base no relatório nativo do "
                        f"Windows (powercfg /batteryreport).")
    return res


def salvar_status_bateria(resultado):
    inicializar_pasta_sig()
    _escrever_json(ARQUIVO_BATERIA_JSON, resultado)


def carregar_status_bateria():
    return _ler_json(ARQUIVO_BATERIA_JSON, None)


# =====================================================================
# BIBLIOTECA TÉCNICA (CRUD EM JSON)
# =====================================================================
_BIBLIOTECA_PADRAO = [
    {"id": "POP-TI-001", "procedimento": "Otimização de rotinas de Sockets e Winsock", "setor": "Suporte Técnico Nível 1"},
    {"id": "POP-TI-002", "procedimento": "Tratamento de integridade e falhas de disco", "setor": "Infraestrutura de Redes"},
    {"id": "POP-TI-003", "procedimento": "Limpeza automatizada de arquivos temporários", "setor": "Atendimento Geral"},
]


def carregar_biblioteca():
    dados = _ler_json(ARQUIVO_BIBLIOTECA, None)
    if not isinstance(dados, list):
        dados = [dict(d) for d in _BIBLIOTECA_PADRAO]
        _escrever_json(ARQUIVO_BIBLIOTECA, dados)
    return dados


def salvar_biblioteca(dados):
    return _escrever_json(ARQUIVO_BIBLIOTECA, dados)


# =====================================================================
# PAPEL TIMBRADO E PDF
# =====================================================================
def aplicar_fusao_papel_timbrado(arquivo_dados_temp):
    if not os.path.exists(ARQUIVO_TIMBRADO_BASE):
        raise FileNotFoundError(f"Arquivo base '{ARQUIVO_TIMBRADO_BASE}' ausente!")
    with open(ARQUIVO_TIMBRADO_BASE, "rb") as f:
        bytes_timbrado = f.read()

    reader_dados = PdfReader(arquivo_dados_temp)
    writer = PdfWriter()
    for pagina in reader_dados.pages:
        # merge_page() muta a página em memória: um leitor novo por página evita
        # que o fundo se acumule/seja referenciado duas vezes (bug do 2º página em diante).
        pag_base = PdfReader(io.BytesIO(bytes_timbrado)).pages[0]
        pag_base.merge_page(pagina)
        writer.add_page(pag_base)
    with open(ARQUIVO_PDF_FINAL, "wb") as fp:
        writer.write(fp)


def registrar_fontes_pdf():
    """Segoe UI (acentos e símbolos) quando disponível; senão Helvetica."""
    pasta = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    normal, negrito = os.path.join(pasta, "segoeui.ttf"), os.path.join(pasta, "segoeuib.ttf")
    if os.path.exists(normal) and os.path.exists(negrito):
        try:
            pdfmetrics.registerFont(TTFont("SegoeUI", normal))
            pdfmetrics.registerFont(TTFont("SegoeUI-Bold", negrito))
            pdfmetrics.registerFontFamily("SegoeUI", normal="SegoeUI", bold="SegoeUI-Bold",
                                          italic="SegoeUI", boldItalic="SegoeUI-Bold")
            return "SegoeUI", "SegoeUI-Bold"
        except Exception as e:
            _stderr(f"Falha ao registrar Segoe UI: {e}")
    return "Helvetica", "Helvetica-Bold"


FONTE_NORMAL, FONTE_NEGRITO = "Helvetica", "Helvetica-Bold"


class _CanvasComPaginacaoReal(reportlab_canvas.Canvas):
    """'Página X de Y' real desenhada sobre a faixa azul do rodapé do timbrado
    (que traz um '1/1' estático na arte de fundo)."""

    def __init__(self, *args, **kwargs):
        reportlab_canvas.Canvas.__init__(self, *args, **kwargs)
        self._paginas_em_buffer = []

    def showPage(self):
        self._paginas_em_buffer.append(dict(self.__dict__))
        self._startPage()  # pyright: ignore[reportAttributeAccessIssue] (API interna do reportlab)

    def save(self):
        total = len(self._paginas_em_buffer)
        for estado_pagina in self._paginas_em_buffer:
            self.__dict__.update(estado_pagina)
            self.saveState()
            self.setFont(FONTE_NEGRITO, 9)
            self.setFillColor(colors.white)
            self.drawRightString(550, 14, f"Página {self.getPageNumber()} de {total}")
            self.restoreState()
            reportlab_canvas.Canvas.showPage(self)
        reportlab_canvas.Canvas.save(self)


def tabela_limpeza_pdf(rel, largura, st_txt, estilo_base):
    """Detalhamento da limpeza por categoria para o laudo (fiel ao que foi apurado)."""
    fmt = limpeza.formatar_bytes
    linhas = [[Paragraph(f"<b>{t}</b>", st_txt) for t in ("Categoria", "Liberado", "Removidos", "Preservados / observação")]]
    for chave, r in rel.get("categorias", {}).items():
        titulo = limpeza.CATEGORIAS_POR_CHAVE[chave].titulo if chave in limpeza.CATEGORIAS_POR_CHAVE else chave
        if r["status"] == "falha":
            obs = f"Falha: {r.get('nota')}"
        else:
            partes = []
            if r["em_uso"]:
                partes.append(f"{r['em_uso']} em uso")
            if r["recentes"]:
                partes.append(f"{r['recentes']} com menos de 24 h")
            if r["links_ignorados"]:
                partes.append(f"{r['links_ignorados']} link(s) ignorado(s) por segurança")
            obs = "; ".join(partes) or "—"
        linhas.append([Paragraph(esc(titulo), st_txt), Paragraph(esc(fmt(r["liberado"])), st_txt),
                       Paragraph(str(r["removidos"]), st_txt), Paragraph(esc(obs), st_txt)])
    linhas.append([Paragraph("<b>Total</b>", st_txt), Paragraph(f"<b>{esc(fmt(rel.get('total_liberado')))}</b>", st_txt),
                   Paragraph("", st_txt), Paragraph("", st_txt)])
    t = Table(linhas, colWidths=[largura * 0.30, largura * 0.16, largura * 0.14, largura * 0.40])
    t.setStyle(estilo_base)
    return [Spacer(1, 4), t,
            Paragraph(f"<b>Usuário-alvo:</b> {esc(rel.get('usuario_alvo'))} &nbsp;•&nbsp; "
                      f"<b>Espaço livre no disco do sistema:</b> antes {esc(fmt(rel.get('livre_antes')))}, "
                      f"depois {esc(fmt(rel.get('livre_depois')))}", st_txt)]


def montar_parecer_final(estado, bateria, memoria):
    """Parecer derivado do que realmente aconteceu na sessão (sem texto fixo)."""
    rot = estado["rotinas"]
    por_status = lambda *ss: [ROTINAS[c].componente for c, v in rot.items() if v["status"] in ss]
    ok, falhas, agendadas = por_status("ok", "verificado"), por_status("falha"), por_status("agendado")

    if not rot:
        partes = ["Nenhuma rotina de reparo foi executada nesta sessão; o laudo registra apenas o inventário e os diagnósticos realizados."]
    else:
        partes = [f"Foram executadas {len(rot)} rotina(s) assistida(s) pelo operador."]
        if ok:
            partes.append("Concluídas com sucesso: " + ", ".join(ok) + ".")
        if agendadas:
            partes.append("Aguardando reinicialização para conclusão: " + ", ".join(agendadas) + ".")
        if falhas:
            partes.append("ATENÇÃO — rotinas com falha (ver anexo de auditoria): " + ", ".join(falhas) + ".")
    lim = estado.get("limpeza")
    if lim and "temp" in rot:
        partes.append(f"A limpeza do sistema liberou {limpeza.formatar_bytes(lim.get('total_liberado'))} em disco.")
    if bateria and bateria.get("saude_percentual") is not None:
        partes.append(f"Saúde residual da bateria apurada em {bateria['saude_percentual']}%.")
    if memoria and memoria.get("status") and not memoria.get("pendente"):
        partes.append(f"Diagnóstico de memória: {memoria['status']}.")
    partes.append("Recomenda-se acompanhar o terminal para validar a estabilidade após as intervenções.")
    return " ".join(partes)


def gerar_pdf_institucional_dinamico(inventario):
    inicializar_pasta_sig()
    global FONTE_NORMAL, FONTE_NEGRITO
    FONTE_NORMAL, FONTE_NEGRITO = registrar_fontes_pdf()
    arquivo_temp = os.path.join(PASTA_SESSAO, "temp_dados.pdf")

    # Remove o relatório anterior ANTES: se esta geração falhar, não sobra um laudo desatualizado.
    try:
        if os.path.exists(ARQUIVO_PDF_FINAL):
            os.remove(ARQUIVO_PDF_FINAL)
    except OSError:
        pass

    estado = obter_estado()
    sessao_id = estado["sessao_id"]
    data_hora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    host, usuario = inventario["hostname"], inventario["usuario"]

    doc = SimpleDocTemplate(arquivo_temp, pagesize=A4, rightMargin=45, leftMargin=45, topMargin=95, bottomMargin=60)
    largura = doc.width
    styles = getSampleStyleSheet()
    mk = lambda nome, **kw: ParagraphStyle(nome, parent=styles["Normal"], **kw)
    azul = colors.HexColor("#003366")
    st_titulo = mk("T", fontName=FONTE_NEGRITO, fontSize=12, leading=16, textColor=azul, spaceAfter=10, keepWithNext=True)
    st_secao = mk("S", fontName=FONTE_NEGRITO, fontSize=11, leading=15, textColor=azul, spaceBefore=10, spaceAfter=6, keepWithNext=True)
    st_neg = mk("B", fontName=FONTE_NEGRITO, fontSize=10, leading=14, spaceBefore=4)
    st_txt = mk("N", fontName=FONTE_NORMAL, fontSize=10, leading=14, alignment=4, spaceAfter=2)
    st_sub = mk("Sub", fontName=FONTE_NORMAL, fontSize=9, leading=12, textColor=colors.HexColor("#4A5568"), alignment=1, spaceBefore=14, keepWithNext=True)
    st_ref = mk("Ref", fontName=FONTE_NEGRITO, fontSize=10, leading=14, textColor=azul)
    st_trans = mk("Tr", fontName=FONTE_NORMAL, fontSize=9.5, leading=13, textColor=colors.HexColor("#334155"), spaceBefore=8, spaceAfter=4)
    st_log = mk("Log", fontName="Courier", fontSize=7.5, leading=10, textColor=colors.HexColor("#334155"))

    estilo_tabela = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F8FAFC")),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ])

    def tabela(linhas, proporcao=(0.35, 0.65)):
        dados = [[Paragraph(f"<b>{esc(a)}</b>" if i == 0 else esc(a), st_txt),
                  Paragraph(f"<b>{esc(b)}</b>" if i == 0 else esc(b), st_txt)] for i, (a, b) in enumerate(linhas)]
        t = Table(dados, colWidths=[largura * proporcao[0], largura * proporcao[1]])
        t.setStyle(estilo_tabela)
        return t

    story = [
        Paragraph("RELATÓRIO TÉCNICO CONSOLIDADO DE EVIDÊNCIAS E REPAROS", st_titulo),
        Paragraph(f"<b>Sessão de Atendimento:</b> {esc(sessao_id)}<br/><b>Data de Emissão:</b> {data_hora}"
                  f"<br/><b>Plataforma:</b> CRT_Assist v{VERSAO_APP} (Compliance)", st_txt),
        Spacer(1, 6),
    ]
    caixa = Table([[Paragraph(f"REFERÊNCIA DO ATENDIMENTO&nbsp;&nbsp;•&nbsp;&nbsp;Sessão <b>{esc(sessao_id)}</b>"
                              f"&nbsp;&nbsp;•&nbsp;&nbsp;Estação <b>{esc(host)}</b>&nbsp;&nbsp;•&nbsp;&nbsp;{data_hora}", st_ref)]],
                  colWidths=[largura])
    caixa.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAF1FB")),
        ("BOX", (0, 0), (-1, -1), 0.75, colors.HexColor("#B9CFEA")),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
    ]))
    story += [caixa, Spacer(1, 10), Paragraph("1. Inventário Automático da Estação", st_secao)]
    story.append(tabela([
        ("Atributo de Hardware/Rede", "Evidência Mapeada no Sistema"),
        ("Nome do Terminal (Hostname)", host), ("Operador Logado", usuario),
        ("Endereço Lógico (IP)", inventario["ip_local"]), ("Endereço Físico (MAC Address)", inventario["mac_address"]),
        ("Interface de Link Ativa", inventario["tipo_conexao"]), ("Subsistema Hyper-V", inventario["hyperv"]),
    ]))
    story.append(Paragraph("↳ Com base neste diagnóstico inicial, as ações a seguir foram avaliadas e executadas "
                           "pelo técnico responsável (seção 2).", st_trans))

    # 2. Ações
    story.append(Paragraph("2. Histórico de Etapas Percorridas e Ações de Reparo", st_secao))
    executadas = [(ROTINAS[c], v) for c, v in estado["rotinas"].items() if c in ROTINAS]
    if not executadas:
        story.append(Paragraph("Nenhuma rotina assistida foi concluída nesta sessão de atendimento.", st_txt))
    for rotina, reg in executadas:
        resultado = STATUS_TEXTO_PDF.get(reg["status"]) or str(reg["status"])
        if reg["status"] == "falha":
            resultado += f" (código de saída {reg.get('codigo')})"
        cmd = f"<font face='Courier'>{esc(rotina.comando)}</font>"
        story += [
            Paragraph(f"• {esc(rotina.titulo_pdf)}", st_neg),
            Paragraph(f"<b>Cenário Inicial:</b> {esc(rotina.cenario)}", st_txt),
            Paragraph(f"<b>Ação Executada:</b> {esc(rotina.acao).replace('{cmd}', cmd)}", st_txt),
            Paragraph(f"<b>Justificativa Técnica:</b> {esc(rotina.justificativa)}", st_txt),
            Paragraph(f"<b>Resultado:</b> {esc(resultado)}", st_txt),
        ]
        if rotina.chave == "temp" and estado.get("limpeza"):
            story += tabela_limpeza_pdf(estado["limpeza"], largura, st_txt, estilo_tabela)

    # 3. Bateria
    bateria = carregar_status_bateria()
    story += [Spacer(1, 6), Paragraph("3. Diagnóstico de Saúde da Bateria (powercfg /batteryreport)", st_secao)]
    if not bateria or not bateria.get("verificado"):
        story.append(Paragraph("O diagnóstico de saúde da bateria não foi executado nesta sessão. Nenhum dado é "
                               "apresentado para evitar texto genérico desvinculado do estado real da máquina.", st_txt))
    elif not bateria.get("tem_bateria"):
        story.append(Paragraph(esc(bateria.get("narrativa", "")), st_txt))
    else:
        story.append(Paragraph("<b>Parecer Técnico:</b> " + esc(bateria.get("narrativa", "")), st_txt))
        ciclos = bateria.get("ciclos")
        story += [Spacer(1, 4), tabela([
            ("Indicador", "Valor Apurado"),
            ("Capacidade de Projeto (fábrica)", f"{bateria.get('capacidade_projeto_mwh')} mWh"),
            ("Capacidade Plena Atual", f"{bateria.get('capacidade_atual_mwh')} mWh"),
            ("Saúde Residual", f"{bateria.get('saude_percentual')}%"),
            ("Ciclos de Carga Registrados", str(ciclos) if ciclos is not None else "Não informado pelo relatório"),
            ("Verificação Realizada em", bateria.get("timestamp", "")),
        ], (0.45, 0.55))]

    # 4. Memória
    memoria = carregar_status_memoria()
    story += [Spacer(1, 6), Paragraph("4. Diagnóstico de Memória RAM (mdsched)", st_secao)]
    if not memoria.get("status"):
        story.append(Paragraph("O Diagnóstico de Memória do Windows não foi executado nesta sessão.", st_txt))
    else:
        story.append(Paragraph(f"<b>Resultado:</b> {esc(memoria['status'])}"
                               + (f" (evento Windows {memoria['evento_id']})" if memoria.get("evento_id") else ""), st_txt))

    # 5. Parecer final dinâmico
    story += [Paragraph("5. Parecer Técnico Final", st_secao),
              Paragraph(esc(montar_parecer_final(estado, bateria, memoria)), st_txt)]

    # Anexo: log bruto + hash
    log = ler_log_auditoria()
    if log.strip():
        story += [Paragraph("Anexo — Log Bruto e Completo de Auditoria da Sessão", st_secao),
                  Paragraph("Registro literal de todas as ações desta sessão, reproduzido na íntegra "
                            "independentemente de constarem narrativamente na seção 2.", st_txt),
                  Paragraph(f"<b>SHA-256 do log:</b> <font face='Courier'>{hashlib.sha256(log.encode('utf-8')).hexdigest()}</font>", st_txt),
                  Paragraph(f"<b>Integridade da trilha encadeada:</b> {esc(descrever_integridade_log(verificar_integridade_log(log)))}", st_txt),
                  Spacer(1, 4)]
        story += [Paragraph(esc(l), st_log) for l in log.strip().split("\n") if l.strip()]

    story += [Paragraph(f"Operador responsável: {esc(usuario)}", st_sub),
              Paragraph("________________________________________________________", st_sub),
              Paragraph("DEPARTAMENTO DE TECNOLOGIA DA INFORMAÇÃO OPERACIONAL<br/>Autarquia Federal CRT-RJ", st_sub)]

    try:
        doc.build(story, canvasmaker=_CanvasComPaginacaoReal)
        aplicar_fusao_papel_timbrado(arquivo_temp)
    finally:
        try:
            os.remove(arquivo_temp)
        except OSError:
            pass


def _nome_seguro(texto):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(texto)).strip(" ._") or "sem_nome"


def exportar_atendimento_para_documentos(inventario):
    """Grava em Documentos\\CRT_Assist\\Relatorios\\<sessão>_<host>\\ o PDF timbrado
    e os dados pertinentes do atendimento. Retorna (pasta, caminho_pdf)."""
    estado = obter_estado()
    sessao_id = estado["sessao_id"]
    host = inventario.get("hostname", "estacao")
    pasta = os.path.join(PASTA_RELATORIOS_EMITIDOS, _nome_seguro(f"{sessao_id}_{host}"))
    os.makedirs(pasta, exist_ok=True)

    destino_pdf = os.path.join(pasta, f"Relatorio_Evidencia_{_nome_seguro(sessao_id)}.pdf")
    shutil.copy2(ARQUIVO_PDF_FINAL, destino_pdf)

    log = ler_log_auditoria()
    bateria, memoria = carregar_status_bateria(), carregar_status_memoria()
    rotinas = {
        c: {"rotina": ROTINAS[c].rotulo if c in ROTINAS else c,
            "comando": ROTINAS[c].comando if c in ROTINAS else None,
            "status": STATUS_TEXTO_PDF.get(v.get("status"), v.get("status")),
            "codigo_saida": v.get("codigo"), "registrado_em_utc": v.get("em")}
        for c, v in estado.get("rotinas", {}).items()
    }
    consolidado = {
        "sistema": f"CRT_Assist v{VERSAO_APP}",
        "sessao_id": sessao_id,
        "sessao_criada_em": estado.get("criada_em"),
        "relatorio_emitido_em": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "inventario": inventario,
        "rotinas_executadas": rotinas,
        "bateria": bateria or None,
        "memoria": memoria or None,
        "parecer_final": montar_parecer_final(estado, bateria, memoria),
        "auditoria_sha256": hashlib.sha256(log.encode("utf-8")).hexdigest() if log else None,
        "auditoria_integridade": verificar_integridade_log(log),
        "limpeza_sistema": estado.get("limpeza"),
        "arquivo_pdf": os.path.basename(destino_pdf),
    }
    _escrever_json(os.path.join(pasta, "dados_atendimento.json"), consolidado)

    for origem, nome in ((ARQUIVO_LOG_AUDITORIA, "auditoria_sistema.log"),
                         (ARQUIVO_BATERIA_HTML, "relatorio_bateria_windows.html")):
        if os.path.exists(origem):
            shutil.copy2(origem, os.path.join(pasta, nome))
    return pasta, destino_pdf


def abrir_no_explorer(caminho):
    """Abre pasta/arquivo SEM privilégio de administrador. os.startfile herdaria a
    elevação do app e abriria navegador/leitor de PDF como administrador; passar o
    caminho ao explorer.exe delega a abertura ao shell do usuário (não elevado)."""
    try:
        subprocess.Popen([caminho_utilitario("explorer"), os.path.normpath(caminho)], cwd=PASTA_SYSTEM32)
        return True
    except OSError as e:
        _stderr(f"Não foi possível abrir {caminho}: {e}")
        return False


# =====================================================================
# THREADS
# =====================================================================
def decodificar_saida_console(bruto):
    try:  # utilitários modernos (WinGet) emitem UTF-8; os clássicos, a codepage OEM
        return bruto.decode("utf-8")
    except UnicodeDecodeError:
        pass
    try:
        return bruto.decode("oem", errors="replace")  # codepage do console do Windows
    except LookupError:
        return bruto.decode("cp850", errors="replace")


_RE_PERCENTUAL = re.compile(r"(\d{1,3}(?:[.,]\d+)?)\s*%")
_RE_PACOTE_WINGET = re.compile(r"^\((\d+)/(\d+)\)\s*(.*)$")  # "(2/7) Encontrado Git [Git.Git] ..."


class CmdWorker(QThread):
    output_signal = Signal(str)
    progress_signal = Signal(int)   # -1 = sem percentual (barra em modo "ocupado")
    etapa_signal = Signal(str)
    finished_signal = Signal(str, int)  # chave da rotina, código de saída

    def __init__(self, chave, comando, confirmar=False):
        super().__init__()
        self.chave, self.comando, self.confirmar = chave, comando, confirmar
        self.saida = []
        self._pacote = None  # (atual, total) no WinGet

    def _processar(self, bruto):
        texto = decodificar_saida_console(bruto).strip()
        if not texto:
            return
        pacote = _RE_PACOTE_WINGET.match(texto)
        if pacote:  # WinGet: progresso geral por pacote, não pelo download de cada um
            atual, total = int(pacote.group(1)), max(1, int(pacote.group(2)))
            self._pacote = (atual, total)
            self.etapa_signal.emit(f"Pacote {atual} de {total}: {pacote.group(3)[:70]}")
            self.progress_signal.emit(int((atual - 1) * 100 / total))
        m = _RE_PERCENTUAL.search(texto)
        if m and not pacote:  # linhas de progresso só movem a barra
            pct = min(100.0, float(m.group(1).replace(",", ".")))
            if self._pacote:
                atual, total = self._pacote
                pct = ((atual - 1) + pct / 100) * 100 / total
            self.progress_signal.emit(int(pct))
        else:
            self.saida.append(texto)
            self.output_signal.emit(texto)

    def run(self):
        self.progress_signal.emit(-1)  # até a ferramenta informar um percentual real
        codigo = -1
        try:
            proc = subprocess.Popen(montar_argv(self.comando), shell=False, stdin=subprocess.PIPE, cwd=PASTA_SYSTEM32,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    creationflags=SEM_JANELA_CONSOLE)
            try:
                if proc.stdin is not None:
                    if self.confirmar:
                        proc.stdin.write((resposta_afirmativa() + "\r\n").encode("ascii"))
                    proc.stdin.close()
            except OSError:
                pass
            saida = cast(io.BufferedReader, proc.stdout)  # stdout=PIPE: nunca é None
            buffer = b""
            while True:
                pedaco = saida.read1(1024)
                if not pedaco:
                    break
                # O SFC emite UTF-16: remover NULs preserva o texto ASCII e mantém o split de linhas coerente.
                buffer += pedaco.replace(b"\x00", b"")
                partes = re.split(rb"[\r\n]+", buffer)
                buffer = partes.pop()
                for p in partes:
                    self._processar(p)
            if buffer:
                self._processar(buffer)
            codigo = proc.wait()
        except FileNotFoundError as e:
            self.output_signal.emit(f"Erro: {e}")
        except Exception as e:
            self.output_signal.emit(f"Erro: {e}")
        self.finished_signal.emit(self.chave, codigo)


def _ferramentas_limpeza():
    """Executores para o motor de limpeza, sempre com caminhos absolutos validados."""
    def powershell(comando, timeout):
        try:
            r = subprocess.run([caminho_utilitario("powershell"), "-NoProfile", "-NonInteractive", "-Command", comando],
                               capture_output=True, text=True, timeout=timeout,
                               creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32, check=False)
            return r.returncode, (r.stdout or "") + (r.stderr or "")
        except (OSError, subprocess.TimeoutExpired) as e:
            return 1, str(e)

    def dism(argumentos, dizer, ao_progresso=None):
        proc = subprocess.Popen([caminho_utilitario("dism")] + argumentos, stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32)
        saida = cast(io.BufferedReader, proc.stdout)  # stdout=PIPE: nunca é None
        buffer = b""
        while True:  # o DISM atualiza o percentual com \r na mesma linha
            pedaco = saida.read1(1024)
            if not pedaco:
                break
            buffer += pedaco.replace(b"\x00", b"")
            partes = re.split(rb"[\r\n]+", buffer)
            buffer = partes.pop()
            for p in partes:
                texto = decodificar_saida_console(p).strip()
                if not texto:
                    continue
                m = _RE_PERCENTUAL.search(texto)
                if m:
                    if ao_progresso:  # percentual REAL do DISM dentro da fatia da categoria
                        ao_progresso(min(100.0, float(m.group(1).replace(",", "."))) / 100)
                else:
                    dizer("   " + texto)
        return proc.wait()

    return limpeza.Ferramentas(powershell=powershell, comando=dism)


class AnaliseLimpezaWorker(QThread):
    """Identifica o usuário logado e estima o espaço de cada categoria (sem apagar nada)."""
    pronto = Signal(dict, dict)

    def run(self):
        perfil = limpeza.obter_perfil_interativo()
        try:
            analise = limpeza.analisar([c.chave for c in limpeza.CATEGORIAS], perfil, _ferramentas_limpeza())
        except Exception as e:
            _stderr(f"Falha na análise de limpeza: {e}")
            analise = {}
        self.pronto.emit(perfil, analise)


class LimpezaSistemaWorker(QThread):
    output_signal = Signal(str)
    progress_signal = Signal(int)
    etapa_signal = Signal(str)
    finished_signal = Signal(str, int)

    def __init__(self, chave, categorias, perfil):
        super().__init__()
        self.chave, self.categorias, self.perfil = chave, categorias, perfil
        self.saida, self.resultado = [], None

    def _dizer(self, texto):
        self.saida.append(texto)
        self.output_signal.emit(texto)

    def run(self):
        self._dizer(f"Usuário-alvo: {self.perfil.get('usuario')} (perfil {self.perfil.get('perfil')})")
        try:
            self.resultado = limpeza.executar(self.categorias, self.perfil, _ferramentas_limpeza(),
                                              self._dizer, self.progress_signal.emit, self.etapa_signal.emit)
        except Exception as e:
            self._dizer(f"Erro na limpeza: {e}")
            self.finished_signal.emit(self.chave, 1)
            return
        cats = self.resultado["categorias"].values()
        algum_ok = any(c["status"] == "ok" for c in cats)
        self._dizer(f"Total liberado: {limpeza.formatar_bytes(self.resultado['total_liberado'])}")
        self.finished_signal.emit(self.chave, 0 if algum_ok else 1)


class BateriaWorker(QThread):
    concluido_signal = Signal(dict)

    def run(self):
        sucesso, erro = executar_relatorio_bateria_powercfg()
        if not sucesso:
            resultado = {"verificado": False, "tem_bateria": False,
                         "timestamp": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                         "capacidade_projeto_mwh": None, "capacidade_atual_mwh": None,
                         "saude_percentual": None, "ciclos": None, "erro": True,
                         "narrativa": f"Não foi possível gerar o relatório de bateria via powercfg. Detalhe técnico: {erro}"}
        else:
            resultado = interpretar_relatorio_bateria()
            resultado["erro"] = False
        self.concluido_signal.emit(resultado)


class InventarioWorker(QThread):
    concluido_signal = Signal(dict)

    def run(self):
        self.concluido_signal.emit(coletar_inventario())


# =====================================================================
# TEMAS (UMA PALETA POR TEMA; O LAYOUT É IDÊNTICO)
# =====================================================================
PALETA_CLARA = {
    "bg": "#F4F6F9", "texto": "#1A202C", "painel": "#FFFFFF", "borda": "#E3E7ED", "borda_side": "#DCE1E7",
    "trilho": "#E9ECEF", "barra": "#007BFF", "cmd_borda": "#CBD5E1", "cmd_fundo": "#F8FAFC", "cmd_texto": "#0F172A",
    "menu_txt": "#4A5568", "menu_hover_bg": "#F5F7FA", "menu_hover_txt": "#003366",
    "menu_sel_bg": "#E6F0FA", "menu_sel_txt": "#004B93", "menu_sel_borda": "#004B93",
    "pend_bg": "#FFFFFF", "pend_txt": "#718096", "pend_borda": "#E2E8F0",
    "ativo_bg": "#EBF8FF", "ativo_txt": "#2B6CB0", "ativo_borda": "#BEE3F8",
    "ok_bg": "#F0FDF4", "ok_txt": "#166534", "ok_borda": "#BBF7D0",
    "btn_bg": "#FFFFFF", "btn_borda": "#E2E8F0", "btn_txt": "#2D3748", "btn_hover_bg": "#F7FAFC",
    "btn_hover_borda": "#CBD5E0", "btn_hover_txt": "#003366", "btn_dis_bg": "#E2E8F0", "btn_dis_txt": "#A0AEC0",
    "grade": "#EDF2F7", "cab_bg": "#F7FAFC", "cab_borda": "#E2E8F0", "cab_txt": "#1A365D",
    "titulo": "#003366", "titulo_alerta": "#9B2C2C", "secao": "#7F8C8D", "sub": "#4A5568", "sessao": "#1E293B",
    "bateria_bg": "rgba(0,123,255,0.08)", "msg_bg": "#F4F6F9", "msg_btn_bg": "#FFFFFF",
    "msg_btn_hover": "#E2E8F0", "msg_btn_borda": "#CBD5E1", "msg_btn_txt": "#2D3748",
    "tema_btn_bg": "#FFFFFF", "tema_btn_borda": "#CBD5E1", "tema_btn_hover": "#EEF4FB",
}
PALETA_ESCURA = {
    "bg": "#0F1524", "texto": "#E2E8F0", "painel": "#161D2E", "borda": "#262F45", "borda_side": "#232B3E",
    "trilho": "#232B3E", "barra": "#3B82F6", "cmd_borda": "#2D3B54", "cmd_fundo": "#161D2E", "cmd_texto": "#E2E8F0",
    "menu_txt": "#A0AEC0", "menu_hover_bg": "#1E273B", "menu_hover_txt": "#7EB6FF",
    "menu_sel_bg": "#1D2942", "menu_sel_txt": "#7EB6FF", "menu_sel_borda": "#3B82F6",
    "pend_bg": "#161D2E", "pend_txt": "#A0AEC0", "pend_borda": "#2D3B54",
    "ativo_bg": "#12233B", "ativo_txt": "#63B3ED", "ativo_borda": "#1F3A5C",
    "ok_bg": "#113023", "ok_txt": "#48D497", "ok_borda": "#1C4A34",
    "btn_bg": "#161D2E", "btn_borda": "#2D3B54", "btn_txt": "#E2E8F0", "btn_hover_bg": "#1E273B",
    "btn_hover_borda": "#3B4C6B", "btn_hover_txt": "#7EB6FF", "btn_dis_bg": "#1A2033", "btn_dis_txt": "#4A5568",
    "grade": "#232B3E", "cab_bg": "#1A2237", "cab_borda": "#262F45", "cab_txt": "#7EB6FF",
    "titulo": "#7EB6FF", "titulo_alerta": "#F56565", "secao": "#94A3B8", "sub": "#A0AEC0", "sessao": "#E2E8F0",
    "bateria_bg": "rgba(59,130,246,0.10)", "msg_bg": "#161D2E", "msg_btn_bg": "#1E273B",
    "msg_btn_hover": "#2A3552", "msg_btn_borda": "#2D3B54", "msg_btn_txt": "#E2E8F0",
    "tema_btn_bg": "#1B2438", "tema_btn_borda": "#334160", "tema_btn_hover": "#243049",
}

_QSS_TEMATICO = Template("""
    QMainWindow, QDialog { background-color: $bg; }
    QLabel { font-family: 'Segoe UI', Arial; color: $texto; font-size: 13px; }
    QLabel#Titulo { font-size: 20px; font-weight: bold; color: $titulo; }
    QLabel#TituloAlerta { font-size: 20px; font-weight: bold; color: $titulo_alerta; }
    QLabel#SecaoTitulo { font-size: 11px; font-weight: 700; color: $secao; }
    QLabel#Subtexto { font-weight: 600; color: $sub; }
    QLabel#SessaoId { font-size: 18px; font-weight: 700; color: $sessao; margin-bottom: 10px; }
    QLabel#BateriaResultado { background-color: $bateria_bg; border: 1px solid $ativo_borda; border-radius: 6px; padding: 12px; }
    QFrame#Sidebar { background-color: $painel; border-right: 1px solid $borda_side; }
    QFrame#Card { background-color: $painel; border: 1px solid $borda; border-radius: 8px; }

    QProgressBar[type="telemetria"] { border: none; background-color: $trilho; height: 10px; border-radius: 5px; text-align: center; color: transparent; }
    QProgressBar[type="telemetria"]::chunk { background-color: $barra; border-radius: 5px; }
    QProgressBar#CmdProgress { border: 1px solid $cmd_borda; background-color: $cmd_fundo; height: 18px; border-radius: 4px;
        text-align: center; color: $cmd_texto; font-weight: bold; font-size: 11px; }
    QProgressBar#CmdProgress::chunk { background-color: #10B981; border-radius: 3px; }

    QPushButton[type="MenuBtn"] { background: transparent; color: $menu_txt; border: none; text-align: left;
        padding: 12px 18px; font-size: 13px; font-weight: 500; border-left: 4px solid transparent; }
    QPushButton[type="MenuBtn"]:hover { background-color: $menu_hover_bg; color: $menu_hover_txt; }
    QPushButton[type="MenuBtn"]:checked { background-color: $menu_sel_bg; color: $menu_sel_txt; font-weight: bold; border-left: 4px solid $menu_sel_borda; }

    QLabel[class="WfPendente"] { background-color: $pend_bg; color: $pend_txt; border: 1px solid $pend_borda; padding: 10px 14px; border-radius: 6px; }
    QLabel[class="WfAtivo"] { background-color: $ativo_bg; color: $ativo_txt; border: 1px solid $ativo_borda; padding: 10px 14px; border-radius: 6px; font-weight: bold; }
    QLabel[class="WfConcluido"] { background-color: $ok_bg; color: $ok_txt; border: 1px solid $ok_borda; padding: 10px 14px; border-radius: 6px; font-weight: bold; }
    QLabel[class="WfFalha"] { background-color: #FEF2F2; color: #991B1B; border: 1px solid #FECACA; padding: 10px 14px; border-radius: 6px; font-weight: bold; }

    QPushButton[type="ActionBtn"] { background-color: $btn_bg; border: 1px solid $btn_borda; border-radius: 6px; padding: 12px 16px;
        font-size: 13px; font-weight: 500; color: $btn_txt; text-align: left; }
    QPushButton[type="ActionBtn"]:hover { background-color: $btn_hover_bg; border-color: $btn_hover_borda; color: $btn_hover_txt; }
    QPushButton[type="ActionBtn"]:disabled { background-color: $btn_dis_bg; color: $btn_dis_txt; }

    QPushButton#BtnTema { background-color: $tema_btn_bg; border: 1px solid $tema_btn_borda; border-radius: 22px; font-size: 18px; }
    QPushButton#BtnTema:hover { background-color: $tema_btn_hover; border-color: $menu_sel_borda; }
    QPushButton#BtnTema:pressed { background-color: $menu_sel_bg; }

    QTableWidget { background-color: $painel; border: 1px solid $btn_borda; border-radius: 6px; gridline-color: $grade; color: $texto; font-size: 13px; }
    QTableWidget::item { color: $texto; padding: 6px; }
    QHeaderView::section { background-color: $cab_bg; padding: 10px; font-weight: bold; border: none; border-bottom: 2px solid $cab_borda; color: $cab_txt; font-size: 13px; }

    QTextEdit#PreviewEdit { background-color: $painel; color: $texto; font-family: 'Segoe UI', Arial; font-size: 13px;
        border: 1px solid $cmd_borda; border-radius: 6px; padding: 12px; }
    QLineEdit { background-color: $painel; color: $texto; border: 1px solid $cmd_borda; border-radius: 4px; padding: 6px; }
    QMessageBox { background-color: $msg_bg; }
    QMessageBox QLabel { color: $texto; font-size: 14px; font-weight: 500; }
    QMessageBox QPushButton, QDialog QPushButton { background-color: $msg_btn_bg; color: $msg_btn_txt; border: 1px solid $msg_btn_borda;
        padding: 6px 18px; border-radius: 4px; min-width: 70px; }
    QMessageBox QPushButton:hover, QDialog QPushButton:hover { background-color: $msg_btn_hover; }
""")

# Estilos independentes de tema (cores fixas de botões de ação e consoles).
_QSS_FIXO = """
    QPushButton[type="BtnAzul"] { background-color: #007BFF; color: white; border-radius: 6px; padding: 15px; font-weight: bold; border: none; }
    QPushButton[type="BtnVerde"] { background-color: #28A745; color: white; border-radius: 6px; padding: 15px; font-weight: bold; border: none; }
    QPushButton[type="BtnRoxo"] { background-color: #8B5CF6; color: white; border-radius: 6px; padding: 15px; font-weight: bold; border: none; }
    QPushButton[type="BtnAzul"]:disabled, QPushButton[type="BtnVerde"]:disabled, QPushButton[type="BtnRoxo"]:disabled { background-color: #94A3B8; }
    QPushButton[type="Neutro"] { background-color: #4B5563; color: white; font-weight: bold; padding: 12px 16px; border-radius: 6px; border: none; margin-top: 10px; }
    QPushButton[type="Neutro"]:hover { background-color: #374151; }
    QPushButton[type="Perigo"] { background-color: #DC2626; color: white; font-weight: bold; padding: 12px 16px; border-radius: 6px; border: none; margin-top: 5px; }
    QPushButton[type="Perigo"]:hover { background-color: #991B1B; }
    QPushButton[type="Sucesso"] { background-color: #166534; color: white; font-weight: bold; padding: 10px 18px; border-radius: 6px; border: none; }
    QPushButton[type="Sucesso"]:hover { background-color: #14532D; }
    QTextEdit#Console { background-color: #0F172A; color: #38BDF8; font-family: 'Consolas'; font-size: 12px; border-radius: 6px; padding: 12px; }
    QTextEdit#LogReparos { background-color: #1E293B; color: #10B981; font-family: 'Consolas'; padding: 12px; border-radius: 6px; }
    QTextEdit#LogAuditoria { background-color: #1A202C; color: #E2E8F0; font-family: 'Consolas'; padding: 12px; border-radius: 6px; }
"""


# Ícones do alternador de tema (vetoriais, sem arquivo externo).
# Lua: exibida no tema claro (ação = escurecer). Sol: exibido no tema escuro.
SVG_ICONE_LUA = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">
  <path d="M20.4 14.6A8.6 8.6 0 0 1 9.4 3.6a8.6 8.6 0 1 0 11 11z"
        fill="#1E3A5F" stroke="#1E3A5F" stroke-width="1.4" stroke-linejoin="round"/>
  <path d="M16.6 4.2l.45 1.15 1.15.45-1.15.45-.45 1.15-.45-1.15-1.15-.45 1.15-.45z" fill="#3B82F6"/>
  <path d="M19.6 8.4l.3.75.75.3-.75.3-.3.75-.3-.75-.75-.3.75-.3z" fill="#3B82F6"/>
</svg>"""

SVG_ICONE_SOL = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">
  <circle cx="12" cy="12" r="4.4" fill="#FBBF24" stroke="#F59E0B" stroke-width="1.2"/>
  <g stroke="#FBBF24" stroke-width="1.9" stroke-linecap="round">
    <line x1="12" y1="2.2" x2="12" y2="4.4"/><line x1="12" y1="19.6" x2="12" y2="21.8"/>
    <line x1="2.2" y1="12" x2="4.4" y2="12"/><line x1="19.6" y1="12" x2="21.8" y2="12"/>
    <line x1="5.07" y1="5.07" x2="6.63" y2="6.63"/><line x1="17.37" y1="17.37" x2="18.93" y2="18.93"/>
    <line x1="5.07" y1="18.93" x2="6.63" y2="17.37"/><line x1="17.37" y1="6.63" x2="18.93" y2="5.07"/>
  </g>
</svg>"""


def renderizar_icone_svg(svg, lado=96):
    """Renderiza SVG em QIcon nítido (tamanho grande, o Qt reduz com suavização)."""
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    if not renderer.isValid():
        raise ValueError("SVG inválido")
    imagem = QImage(lado, lado, QImage.Format.Format_ARGB32_Premultiplied)
    imagem.fill(Qt.GlobalColor.transparent)
    pintor = QPainter(imagem)
    pintor.setRenderHint(QPainter.RenderHint.Antialiasing)
    renderer.render(pintor)
    pintor.end()
    return QIcon(QPixmap.fromImage(imagem))


def gerar_qss(paleta):
    return _QSS_TEMATICO.substitute(paleta) + _QSS_FIXO


QSS_TEMA_CLARO = gerar_qss(PALETA_CLARA)
QSS_TEMA_ESCURO = gerar_qss(PALETA_ESCURA)


# =====================================================================
# DIÁLOGO DO CRUD DA BIBLIOTECA
# =====================================================================
class DialogoProcedimento(QDialog):
    def __init__(self, parent, dados=None):
        super().__init__(parent)
        dados = dados or {}
        self.setWindowTitle("Procedimento Técnico")
        self.setMinimumWidth(500)
        form = QFormLayout(self)
        self.ed_id = QLineEdit(dados.get("id", ""))
        self.ed_proc = QLineEdit(dados.get("procedimento", ""))
        self.ed_setor = QLineEdit(dados.get("setor", ""))
        form.addRow("ID Manual:", self.ed_id)
        form.addRow("Procedimento:", self.ed_proc)
        form.addRow("Setor Alvo:", self.ed_setor)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        botoes.accepted.connect(self._validar)
        botoes.rejected.connect(self.reject)
        form.addRow(botoes)

    def _validar(self):
        if not all(c.text().strip() for c in (self.ed_id, self.ed_proc, self.ed_setor)):
            QMessageBox.warning(self, "Campos obrigatórios", "Preencha ID, procedimento e setor.")
            return
        self.accept()

    def dados(self):
        return {"id": self.ed_id.text().strip(), "procedimento": self.ed_proc.text().strip(),
                "setor": self.ed_setor.text().strip()}


class DialogoLimpeza(QDialog):
    """Prévia da limpeza: o técnico vê o espaço de cada categoria e escolhe o que apagar."""

    def __init__(self, parent, perfil, analise):
        super().__init__(parent)
        self.analise = analise
        self.setWindowTitle("Limpeza do Sistema — Análise Prévia — CRT-RJ")
        self.setMinimumSize(980, 620)
        lay = QVBoxLayout(self)
        cab = QLabel(f"<b>Usuário logado na estação:</b> {esc(perfil.get('usuario') or '—')}"
                     f"<br><b>Perfil:</b> {esc(perfil.get('perfil'))}"
                     "<br>Nada foi apagado ainda. Marque as categorias e confirme. Arquivos em uso e com menos "
                     "de 24 horas são preservados. A pasta Prefetch não é limpa (o Windows a usa para acelerar "
                     "a inicialização).")
        cab.setWordWrap(True)
        lay.addWidget(cab)

        self.tabela = QTableWidget(len(limpeza.CATEGORIAS), 4)
        self.tabela.setHorizontalHeaderLabels(["Categoria", "O que é", "Estimativa", "Duração"])
        self.tabela.verticalHeader().setVisible(False)
        self.tabela.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.tabela.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        cab_h = self.tabela.horizontalHeader()
        cab_h.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        cab_h.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        cab_h.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        cab_h.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        for i, cat in enumerate(limpeza.CATEGORIAS):
            dados = analise.get(cat.chave, {})
            item = QTableWidgetItem(("⚠️ " if cat.aviso else "") + cat.titulo)
            item.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
            disponivel = dados.get("estimavel", True) or dados.get("nota") == "apurado ao final"
            item.setCheckState(Qt.CheckState.Checked if cat.marcada and disponivel else Qt.CheckState.Unchecked)
            item.setData(Qt.ItemDataRole.UserRole, cat.chave)
            self.tabela.setItem(i, 0, item)
            self.tabela.setItem(i, 1, QTableWidgetItem(cat.descricao))
            if dados.get("estimavel", True):
                estimativa = limpeza.formatar_bytes(dados.get("bytes", 0))
                if dados.get("itens"):
                    estimativa += f"  ({dados['itens']} arq.)"
            else:
                estimativa = dados.get("nota") or "—"
            self.tabela.setItem(i, 2, QTableWidgetItem(estimativa))
            self.tabela.setItem(i, 3, QTableWidgetItem(cat.tempo))
        self.tabela.setWordWrap(True)
        self.tabela.setStyleSheet(
            "QTableWidget::indicator { width: 16px; height: 16px; border: 2px solid #64748B; border-radius: 4px; background: #FFFFFF; }"
            "QTableWidget::indicator:checked { background: #2563EB; border-color: #2563EB; }")
        self.tabela.itemChanged.connect(self._atualizar_total)
        lay.addWidget(self.tabela)

        self.lbl_total = QLabel()
        self.lbl_total.setObjectName("Subtexto")
        lay.addWidget(self.lbl_total)
        botoes = QDialogButtonBox()
        self.btn_ok = botoes.addButton("Limpar categorias selecionadas", QDialogButtonBox.ButtonRole.AcceptRole)
        botoes.addButton("Cancelar", QDialogButtonBox.ButtonRole.RejectRole)
        botoes.accepted.connect(self._confirmar)
        botoes.rejected.connect(self.reject)
        lay.addWidget(botoes)
        self._atualizar_total()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self.tabela.resizeRowsToContents)  # após as larguras finais: texto completo

    def selecionadas(self):
        itens = (self.tabela.item(i, 0) for i in range(self.tabela.rowCount()))
        return [item.data(Qt.ItemDataRole.UserRole) for item in itens
                if item is not None and item.checkState() == Qt.CheckState.Checked]

    def _atualizar_total(self, *_):
        sel = self.selecionadas()
        total = sum(self.analise.get(c, {}).get("bytes", 0) for c in sel)
        extra = " + componentes do Windows (apurado ao final)" if "componentes" in sel else ""
        self.lbl_total.setText(f"Estimativa total selecionada: {limpeza.formatar_bytes(total)}{extra}")
        self.btn_ok.setEnabled(bool(sel))

    def _confirmar(self):
        avisos = [limpeza.CATEGORIAS_POR_CHAVE[c] for c in self.selecionadas() if limpeza.CATEGORIAS_POR_CHAVE[c].aviso]
        for cat in avisos:
            if QMessageBox.question(self, f"Confirmar: {cat.titulo}",
                                    f"{cat.aviso}\n\nEsta ação não pode ser desfeita. Deseja incluir esta categoria?",
                                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) \
                    != QMessageBox.StandardButton.Yes:
                return
        self.accept()


# =====================================================================
# INTERFACE GRÁFICA
# =====================================================================
class CRT_Assist_App(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CRT_Assist - Plataforma Institucional de Workflow Assistivo")
        self.setMinimumSize(1180, 700)
        self.resize(1240, 740)
        caminho_logo = localizar_arquivo_logo()
        if caminho_logo:
            self.setWindowIcon(QIcon(caminho_logo))

        self.tema_escuro_ativo = False
        self.setStyleSheet(QSS_TEMA_CLARO)
        self.ultimo_resultado_bateria = carregar_status_bateria()
        self.inventario = {}
        self.worker: CmdWorker | LimpezaSistemaWorker | None = None
        self.aviso_abertura: str | None = None
        self._ocupado = False
        self.botoes_comando = []
        self._timer_ocultar = QTimer(self)
        self._timer_ocultar.setSingleShot(True)
        self._timer_ocultar.timeout.connect(self._ocultar_progresso)
        self.progresso = Progresso()
        self._timer_progresso = QTimer(self)
        self._timer_progresso.timeout.connect(self._tick_progresso)

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QHBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # Sidebar
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(260)
        side = QVBoxLayout(sidebar)
        side.setContentsMargins(0, 15, 0, 15)
        side.setSpacing(2)

        self.lbl_logo_img = QLabel()
        self.lbl_logo_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_logo_img.setStyleSheet("margin: 10px 0px 20px 0px; padding: 0px; border: none;")
        self.carregar_logo_local()
        side.addWidget(self.lbl_logo_img)

        self.btns_menu = []
        for i, texto in enumerate(["📋 Atendimento", "🔍 Diagnóstico", "⚡ Reparos Rápidos",
                                   "📄 Relatórios Evidências", "🛡️ Auditoria Logs", "📚 Biblioteca Técnica (CRUD)"]):
            b = QPushButton(texto)
            b.setProperty("type", "MenuBtn")
            b.setCheckable(True)
            b.setAutoExclusive(True)
            b.clicked.connect(lambda _=False, idx=i: self.navegar(idx))
            side.addWidget(b)
            self.btns_menu.append(b)
        self.btns_menu[0].setChecked(True)
        side.addStretch()

        self.lbl_direitos = QLabel(
            "© CRT-RJ — Todos os direitos reservados.\n"
            "Uso exclusivo para pesquisa.\n"
            "Desenvolvido por Luiz Claudio"
        )
        self.lbl_direitos.setWordWrap(True)
        self.lbl_direitos.setStyleSheet("font-size: 9px; color: #95A5A6; padding: 4px 10px;")
        side.addWidget(self.lbl_direitos)

        self.lbl_status_bar = QLabel(f"  Conectado v{VERSAO_APP} | Pronto")
        self.lbl_status_bar.setStyleSheet("font-size: 11px; color: #95A5A6;")
        side.addWidget(self.lbl_status_bar)
        main_layout.addWidget(sidebar)

        self.abas_sistema = QStackedWidget()
        main_layout.addWidget(self.abas_sistema)

        self.construir_tela_atendimento()
        self.construir_tela_diagnostico_real()
        self.construir_tela_reparos_real()
        self.construir_tela_relatorios_real()
        self.construir_tela_auditoria_real()
        self.construir_tela_biblioteca_real()

        self.atualizar_workflow()
        self.iniciar_coleta_inventario()
        self.inicializar_telemetria()

        if "--post-reboot" in sys.argv:
            QTimer.singleShot(1200, self.executar_verificacao_automatica_pos_boot)

        # Botão flutuante de tema
        self.btn_alternar_tema = QPushButton("🌙", self)
        self.btn_alternar_tema.setObjectName("BtnTema")
        self.btn_alternar_tema.setFixedSize(44, 44)
        self.btn_alternar_tema.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_alternar_tema.setToolTip("Ativar tema escuro")
        self.btn_alternar_tema.setAccessibleName("Alternar tema claro/escuro")
        self.icon_sun, self.icon_moon = self._carregar_icones_tema()
        if self.icon_moon:
            self.btn_alternar_tema.setText("")
            self.btn_alternar_tema.setIcon(self.icon_moon)
            self.btn_alternar_tema.setIconSize(QSize(24, 24))
        self.btn_alternar_tema.clicked.connect(self.alternar_tema)
        self.btn_alternar_tema.raise_()

    # ---------- infraestrutura de UI ----------
    @staticmethod
    def _carregar_icones_tema():
        """Ícones vetoriais (sol/lua) renderizados em alta resolução; None se falhar."""
        try:
            return renderizar_icone_svg(SVG_ICONE_SOL), renderizar_icone_svg(SVG_ICONE_LUA)
        except Exception as e:
            _stderr(f"Falha ao renderizar ícones de tema: {e}")
            return None, None

    def resizeEvent(self, event):
        if hasattr(self, "btn_alternar_tema"):  # canto esquerdo da sidebar, acima do rodapé
            self.btn_alternar_tema.move(10, self.height() - 84 - self.btn_alternar_tema.height())
        super().resizeEvent(event)

    def closeEvent(self, event):
        if self._ocupado and QMessageBox.question(
                self, "Rotina em andamento",
                "Há uma rotina em execução. Fechar agora pode interrompê-la.\n\nDeseja fechar mesmo assim?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            event.ignore()
            return
        event.accept()

    def alternar_tema(self):
        self.tema_escuro_ativo = not self.tema_escuro_ativo
        self.setStyleSheet(QSS_TEMA_ESCURO if self.tema_escuro_ativo else QSS_TEMA_CLARO)
        if self.icon_sun and self.icon_moon:
            self.btn_alternar_tema.setIcon(self.icon_sun if self.tema_escuro_ativo else self.icon_moon)
            self.btn_alternar_tema.setToolTip("Ativar tema claro" if self.tema_escuro_ativo else "Ativar tema escuro")
        else:
            self.btn_alternar_tema.setText("☀️" if self.tema_escuro_ativo else "🌙")

    def navegar(self, indice):
        atualizadores = {1: self.atualizar_tabela_diagnostico, 3: self.atualizar_aba_relatorios,
                         4: self.atualizar_aba_auditoria, 5: self.atualizar_tabela_crud}
        if indice in atualizadores:
            atualizadores[indice]()
        self.btns_menu[indice].setChecked(True)
        self.abas_sistema.setCurrentIndex(indice)

    @staticmethod
    def _aplicar_classe(label, classe, texto):
        label.setProperty("class", classe)
        label.setText(texto)
        label.style().unpolish(label)
        label.style().polish(label)

    @staticmethod
    def _rotulo(texto, nome_objeto):
        lbl = QLabel(texto)
        lbl.setObjectName(nome_objeto)
        return lbl

    def _novo_botao_rotina(self, rotina):
        botao = QPushButton(rotina.rotulo)
        botao.setProperty("type", rotina.estilo)
        botao.clicked.connect(lambda _=False, c=rotina.chave: self.executar_rotina(c))
        self.botoes_comando.append(botao)
        return botao

    # ---------- ABA 1: ATENDIMENTO ----------
    def construir_tela_atendimento(self):
        widget = QWidget()
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(25, 25, 25, 25)
        layout.setSpacing(25)

        esquerda = QVBoxLayout()
        esquerda.setSpacing(20)

        card_inv = QFrame()
        card_inv.setObjectName("Card")
        inv = QVBoxLayout(card_inv)
        inv.setContentsMargins(20, 20, 20, 20)
        inv.addWidget(self._rotulo("INVENTÁRIO E PRÉ-DIAGNÓSTICO AUTOMÁTICO", "SecaoTitulo"))
        self.lbl_sessao = self._rotulo(f"Sessão ID: {obter_estado()['sessao_id']}", "SessaoId")
        inv.addWidget(self.lbl_sessao)

        grade = QGridLayout()
        grade.setSpacing(10)
        self.lbl_host, self.lbl_user = QLabel("🖥️ Host: Coletando..."), QLabel("👤 Usuário: Coletando...")
        self.lbl_ip, self.lbl_rede_tipo = QLabel("🌐 IP Local: Coletando..."), QLabel("📶 Conexão: Coletando...")
        self.lbl_mac, self.lbl_hyperv_status = QLabel("🏷️ MAC: Coletando..."), QLabel("⚙️ Hyper-V: Coletando...")
        for lbl, (r, c) in zip([self.lbl_host, self.lbl_rede_tipo, self.lbl_user, self.lbl_mac, self.lbl_ip, self.lbl_hyperv_status],
                               [(0, 0), (0, 1), (1, 0), (1, 1), (2, 0), (2, 1)]):
            grade.addWidget(lbl, r, c)
        inv.addLayout(grade)
        esquerda.addWidget(card_inv)

        card_tel = QFrame()
        card_tel.setObjectName("Card")
        tel = QVBoxLayout(card_tel)
        tel.setContentsMargins(20, 18, 20, 18)
        tel.addWidget(self._rotulo("TELEMETRIA EM TEMPO REAL", "SecaoTitulo"))
        barras = QHBoxLayout()
        self.lbl_cpu_text, self.pbar_cpu = QLabel("Consumo CPU: 0%"), QProgressBar()
        self.lbl_ram_text, self.pbar_ram = QLabel("Consumo Memória RAM: 0%"), QProgressBar()
        for lbl, pbar in ((self.lbl_cpu_text, self.pbar_cpu), (self.lbl_ram_text, self.pbar_ram)):
            pbar.setProperty("type", "telemetria")
            pbar.setValue(0)
            v = QVBoxLayout()
            v.addWidget(lbl)
            v.addWidget(pbar)
            barras.addLayout(v)
        tel.addLayout(barras)
        self.lbl_temp_info = QLabel()
        self.lbl_temp_info.setStyleSheet("color: #E67E22; font-weight: 600; font-size: 12px; margin-top: 8px;")
        self.lbl_temp_info.setVisible(False)  # só aparece se houver sensor (raro no Windows)
        tel.addWidget(self.lbl_temp_info)
        esquerda.addWidget(card_tel)

        esquerda.addWidget(QLabel("💻 Console de Inicialização e Alertas:"))
        self.txt_console = QTextEdit()
        self.txt_console.setObjectName("Console")
        self.txt_console.setReadOnly(True)
        esquerda.addWidget(self.txt_console)

        self.lbl_progress_status = self._rotulo("Aguardando execução de rotinas...", "Subtexto")
        self.pbar_comando_real = QProgressBar()
        self.pbar_comando_real.setObjectName("CmdProgress")
        self.pbar_comando_real.setVisible(False)
        esquerda.addWidget(self.lbl_progress_status)
        esquerda.addWidget(self.pbar_comando_real)
        layout.addLayout(esquerda, stretch=6)

        direita = QVBoxLayout()
        direita.setSpacing(15)
        direita.addWidget(self._rotulo("WORKFLOW ASSISTIVO OPERACIONAL", "SecaoTitulo"))
        self.lbl_wf_passo1 = QLabel("✅ Passo 1: Diagnóstico inicial executado")
        self.lbl_wf_passo1.setProperty("class", "WfConcluido")
        self.lbl_wf_passo2 = QLabel("🔵 Passo 2: Instrução pronta. Aguardando operador")
        self.lbl_wf_passo2.setProperty("class", "WfAtivo")
        self.lbl_wf_passo3 = QLabel()
        for lbl in (self.lbl_wf_passo1, self.lbl_wf_passo2, self.lbl_wf_passo3):
            direita.addWidget(lbl)
        direita.addSpacerItem(QSpacerItem(20, 5, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed))

        direita.addWidget(self._rotulo("PAINEL DE EXECUÇÃO ASSISTIDA", "SecaoTitulo"))
        for rotina in ROTINAS.values():
            if rotina.painel == "atendimento":
                direita.addWidget(self._novo_botao_rotina(rotina))

        self.btn_teste_memoria = QPushButton("🧠 Diagnóstico de Memória do Windows (mdsched.exe)")
        self.btn_teste_memoria.setProperty("type", "ActionBtn")
        self.btn_teste_memoria.setToolTip("Abre o Diagnóstico de Memória do Windows; o resultado é consultado após a reinicialização.")
        self.btn_teste_memoria.clicked.connect(self.acionar_teste_memoria)
        self.botoes_comando.append(self.btn_teste_memoria)
        direita.addWidget(self.btn_teste_memoria)

        self.btn_reboot_assistido = QPushButton("🔄 Agendar Reboot e Auto-Inicialização")
        self.btn_reboot_assistido.setProperty("type", "Neutro")
        self.btn_reboot_assistido.clicked.connect(self.acao_reboot_automatizado)
        direita.addWidget(self.btn_reboot_assistido)

        self.btn_reset_atendimento = QPushButton("🔄 Finalizar e Iniciar Novo Atendimento")
        self.btn_reset_atendimento.setProperty("type", "Perigo")
        self.btn_reset_atendimento.clicked.connect(self.acao_resetar_sistema_atendimento)
        direita.addWidget(self.btn_reset_atendimento)
        direita.addStretch()
        layout.addLayout(direita, stretch=4)
        self.abas_sistema.addWidget(widget)

    def atualizar_workflow(self):
        """Passo 3 reflete o estado real das rotinas (não 'qualquer comando terminou')."""
        regs = obter_estado()["rotinas"]
        status = [v["status"] for v in regs.values()]
        chk = regs.get("chkdsk", {}).get("status")
        if chk == "verificado":
            self._aplicar_classe(self.lbl_wf_passo3, "WfConcluido", "✅ Passo 3: Verificação pós-reboot concluída.")
        elif chk == "agendado":
            self._aplicar_classe(self.lbl_wf_passo3, "WfAtivo", "⏳ Passo 3: Aguardando reinicialização para validar o chkdsk")
        elif "falha" in status:
            self._aplicar_classe(self.lbl_wf_passo3, "WfFalha", "⚠️ Passo 3: Há rotinas com falha — revisar o log")
        elif status:
            self._aplicar_classe(self.lbl_wf_passo3, "WfConcluido", "✅ Passo 3: Rotinas operacionais concluídas.")
        else:
            self._aplicar_classe(self.lbl_wf_passo3, "WfPendente", "🟣 Passo 3: Validação pós-reparo pendente")

    # ---------- inventário ----------
    def iniciar_coleta_inventario(self):
        registrar_log(
            f"Sessão {obter_estado()['sessao_id']} iniciada. Modo: "
            f"{'EXE compilado (PyInstaller)' if getattr(sys, 'frozen', False) else 'Script Python direto'} | "
            f"Pasta base: {DIRETORIO_BASE} | Pasta de sessão: {PASTA_SESSAO}")
        self.worker_inventario = InventarioWorker()
        self.worker_inventario.concluido_signal.connect(self.receber_inventario)
        self.worker_inventario.start()

    def receber_inventario(self, dados):
        self.inventario = dados
        self.lbl_host.setText(f"🖥️ Host: {dados['hostname']}")
        self.lbl_user.setText(f"👤 Usuário: {dados['usuario']}")
        self.lbl_ip.setText(f"🌐 IP Local: {dados['ip_local']}")
        self.lbl_rede_tipo.setText(f"📶 Conexão: {dados['tipo_conexao']}")
        self.lbl_mac.setText(f"🏷️ MAC: {dados['mac_address']}")
        self.lbl_hyperv_status.setText(f"⚙️ Hyper-V: {dados['hyperv']}")
        _escrever_json(ARQUIVO_PRE_DIAG, dados)
        self.txt_console.setText(
            "============================================================\n"
            " 🔍 RELATÓRIO DO PRÉ-DIAGNÓSTICO AUTOMÁTICO\n"
            "============================================================\n"
            f" • Identificação concluída para o host {dados['hostname']} (sessão {dados['sessao_id']}).\n"
            " • O painel de relatórios em PDF timbrado está liberado para compilação.\n"
            "------------------------------------------------------------\n"
            f" 📁 Pasta de sessão em uso: {PASTA_SESSAO}\n"
            " ⚠️  Se um relatório sair sem as ações executadas, confira se este é o MESMO\n"
            "    caminho usado quando as rotinas foram disparadas (.py vs .exe).")
        if getattr(self, "aviso_abertura", None):
            self.txt_console.append(f"\n 🔄 {self.aviso_abertura}")

    # ---------- ABA 2: DIAGNÓSTICO ----------
    def construir_tela_diagnostico_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)
        layout.addWidget(self._rotulo("Módulo: Diagnóstico Avançado de Integridade", "Titulo"))

        self.table_diag = QTableWidget(0, 3)
        self.table_diag.setHorizontalHeaderLabels(["Componente Triado", "Status Operacional", "Anomalia / Parecer Técnico"])
        self.table_diag.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table_diag.setWordWrap(True)
        cab = self.table_diag.horizontalHeader()
        cab.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        cab.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        cab.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.table_diag)

        topo = QHBoxLayout()
        lbl = QLabel("🔋 Diagnóstico de Saúde da Bateria (powercfg /batteryreport):")
        lbl.setStyleSheet("font-weight: 600;")
        self.btn_abrir_bateria_bruto = QPushButton("📂 Abrir Relatório Bruto (HTML)")
        self.btn_abrir_bateria_bruto.setProperty("type", "ActionBtn")
        self.btn_abrir_bateria_bruto.clicked.connect(self.acao_abrir_relatorio_bateria_bruto)
        self.btn_verificar_bateria = QPushButton("Executar Verificação de Bateria")
        self.btn_verificar_bateria.setProperty("type", "ActionBtn")
        self.btn_verificar_bateria.clicked.connect(self.acionar_verificacao_bateria)
        topo.addWidget(lbl)
        topo.addStretch()
        topo.addWidget(self.btn_abrir_bateria_bruto)
        topo.addWidget(self.btn_verificar_bateria)
        layout.addLayout(topo)

        self.lbl_bateria_resultado = self._rotulo(
            "Diagnóstico ainda não executado nesta sessão. Clique em \"Executar Verificação de Bateria\" "
            "para gerar o relatório nativo do Windows e obter o parecer em Português.", "BateriaResultado")
        self.lbl_bateria_resultado.setWordWrap(True)
        if self.ultimo_resultado_bateria and self.ultimo_resultado_bateria.get("narrativa"):
            self.lbl_bateria_resultado.setText(self.ultimo_resultado_bateria["narrativa"])
        layout.addWidget(self.lbl_bateria_resultado)
        self.abas_sistema.addWidget(widget)

    def acao_abrir_relatorio_bateria_bruto(self):
        if not os.path.exists(ARQUIVO_BATERIA_HTML):
            QMessageBox.information(self, "Relatório Indisponível",
                                    "O relatório de bateria ainda não foi gerado nesta sessão. "
                                    "Clique em \"Executar Verificação de Bateria\" primeiro.")
            return
        caminho = os.path.abspath(ARQUIVO_BATERIA_HTML)
        if not abrir_no_explorer(caminho):  # navegador abre SEM privilégio de administrador
            QMessageBox.warning(self, "Aviso", f"Não foi possível abrir automaticamente.\nCaminho: {caminho}")

    def acionar_verificacao_bateria(self):
        self.btn_verificar_bateria.setEnabled(False)
        self.btn_verificar_bateria.setText("Executando powercfg /batteryreport...")
        self.lbl_bateria_resultado.setText("⏳ Gerando e interpretando o relatório de bateria em segundo plano, aguarde...")
        registrar_log("Rotina iniciada: 'powercfg /batteryreport'")
        self.worker_bateria = BateriaWorker()
        self.worker_bateria.concluido_signal.connect(self.receber_resultado_bateria)
        self.worker_bateria.start()

    def receber_resultado_bateria(self, r):
        self.btn_verificar_bateria.setEnabled(True)
        self.btn_verificar_bateria.setText("Executar Verificação de Bateria")
        self.ultimo_resultado_bateria = r
        salvar_status_bateria(r)
        self.lbl_bateria_resultado.setText(r.get("narrativa", "Não foi possível elaborar o parecer."))

        if r.get("erro"):
            marcador = "Falha na execução: 'powercfg /batteryreport'"
        elif not r.get("tem_bateria"):
            marcador = "Sucesso na conclusão da etapa: 'powercfg /batteryreport' (sem bateria detectada)"
        elif r.get("saude_percentual") is not None:
            marcador = (f"Sucesso na conclusão da etapa: 'powercfg /batteryreport' (saude={r['saude_percentual']}%, "
                        f"projeto={r['capacidade_projeto_mwh']}mWh, atual={r['capacidade_atual_mwh']}mWh)")
        else:
            marcador = "Sucesso na conclusão da etapa: 'powercfg /batteryreport' (dados parciais)"
        registrar_log(marcador)
        self.atualizar_tabela_diagnostico()
        self._avisar_se_bateria_desgastada(r)

    def _avisar_se_bateria_desgastada(self, r):
        if not r.get("tem_bateria") or not r.get("verificado"):
            return
        saude, ciclos, excessivos = r.get("saude_percentual"), r.get("ciclos"), r.get("ciclos_acima_referencia")
        if not ((saude is not None and saude < 60) or excessivos):
            return
        linhas = ["⚠️ Esta bateria apresenta sinais de desgaste relevante:", ""]
        if saude is not None:
            linhas.append(f"• Saúde residual: {saude}% da capacidade original de fábrica.")
        if ciclos is not None:
            linhas.append(f"• Ciclos de carga: {ciclos}{' (acima da referência interna)' if excessivos else ''}.")
        linhas += ["", "Recomendação: considerar a substituição da bateria e registrar esta condição no atendimento."]
        QMessageBox.warning(self, "Bateria com Desgaste Relevante", "\n".join(linhas))

    def _status_resumido_bateria(self):
        r = self.ultimo_resultado_bateria
        if not r or not r.get("verificado"):
            return "🔎 Não Verificado", "Diagnóstico de bateria ainda não executado nesta sessão. Utilize o botão abaixo da tabela."
        if not r.get("tem_bateria"):
            return "➖ Não Aplicável", "Nenhuma bateria detectada pelo relatório nativo do Windows (desktop ou terminal sem bateria)."
        saude = r.get("saude_percentual")
        if saude is None:
            return "⚠️ Dados Parciais", r.get("narrativa", "Não foi possível extrair a capacidade da bateria.")
        if saude >= 80:
            return f"🟢 Saudável ({saude}%)", r.get("narrativa", "")
        if saude >= 60:
            return f"🟡 Desgaste Moderado ({saude}%)", r.get("narrativa", "")
        return f"🔴 Desgaste Acentuado ({saude}%)", r.get("narrativa", "")

    def _status_resumido_memoria(self):
        r = carregar_status_memoria()
        status = r.get("status")
        if not status:
            return "🔎 Não Verificado", "O Diagnóstico de Memória do Windows ainda não foi executado pelo painel assistido."
        if r.get("pendente"):
            return "⏳ Aguardando Reinicialização", status
        if status == "Sem erros detectados":
            return "🟢 Sem Erros", r.get("mensagem") or "O Windows não detectou erros de memória."
        if status == "Erros de memória detectados":
            return "🔴 Erros Detectados", r.get("mensagem") or "O Windows registrou erros no diagnóstico de memória."
        return "⚠️ Resultado Indisponível", status

    def atualizar_tabela_diagnostico(self):
        regs = obter_estado()["rotinas"]
        linhas = []
        for rotina in ROTINAS.values():
            reg = regs.get(rotina.chave)
            st = reg["status"] if reg else None
            if st is None:
                parecer = rotina.parecer_pendente
            elif st == "falha":
                parecer = f"A rotina terminou com código de saída {reg.get('codigo')}. Consulte o log de auditoria e repita."
            elif st == "agendado":
                parecer = rotina.parecer_agendado or "Agendada para a próxima inicialização."
            else:
                parecer = rotina.parecer_ok
            linhas.append((rotina.componente, STATUS_ROTULO[st], parecer))

        hv = self.inventario.get("hyperv")
        if hv is None:
            linhas.append(("Subsistema de Virtualização", "🔎 Coletando", "Inventário em andamento."))
        else:
            linhas.append(("Subsistema de Virtualização", "🟢 Ativo" if "Ativo" in hv else "⚪ " + hv,
                           f"Serviço de gerenciamento do Hyper-V (VMMS): {hv}."))
        linhas.append(("Saúde da Bateria (powercfg)", *self._status_resumido_bateria()))
        linhas.append(("Memória RAM (mdsched)", *self._status_resumido_memoria()))

        self.table_diag.setRowCount(len(linhas))
        for i, linha in enumerate(linhas):
            for j, valor in enumerate(linha):
                self.table_diag.setItem(i, j, QTableWidgetItem(valor))
        self.table_diag.resizeRowsToContents()

    # ---------- memória / pós-boot ----------
    def acionar_teste_memoria(self):
        if QMessageBox.question(
                self, "Diagnóstico de Memória do Windows",
                "O utilitário nativo pode solicitar a reinicialização do computador para testar a memória. "
                "O CRT_Assist será reaberto na próxima entrada do usuário e consultará o resultado registrado pelo Windows.\n\n"
                "Deseja abrir o Diagnóstico de Memória agora?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return

        dados = {"pendente": True, "solicitado_em": datetime.now(UTC).isoformat(),
                 "boot_time": psutil.boot_time(), "status": "Aguardando execução do Diagnóstico de Memória"}
        if not salvar_status_memoria(dados) or not registrar_abertura_pos_reboot():
            remover_abertura_pos_reboot()
            dados.update(pendente=False, status="Retomada automática não configurada")
            salvar_status_memoria(dados)
            QMessageBox.warning(self, "Não foi possível preparar a retomada",
                                "O CRT_Assist não conseguiu salvar o estado do diagnóstico ou programar a reabertura "
                                "automática. Verifique as permissões e tente novamente.")
            return

        try:
            subprocess.Popen([caminho_utilitario("mdsched")], creationflags=SEM_JANELA_CONSOLE, cwd=PASTA_SYSTEM32)
            registrar_log("Diagnóstico de memória iniciado via mdsched.exe; retomada pós-boot registrada.")
            self.txt_console.append(">>> [MEMÓRIA] Diagnóstico do Windows aberto; aguardando agendamento e resultado após reiniciar.")
            self.atualizar_tabela_diagnostico()
        except OSError as e:
            remover_abertura_pos_reboot()
            dados.update(pendente=False, status="Falha ao iniciar o utilitário")
            salvar_status_memoria(dados)
            QMessageBox.warning(self, "Falha ao abrir o diagnóstico", f"Não foi possível iniciar mdsched.exe: {e}")

    def executar_verificacao_automatica_pos_boot(self):
        self.txt_console.append("\n>>> [SISTEMA CONTINUIDADE] Inicializando validação assistida pós-reboot...")
        self.navegar(1)

        rm = verificar_status_memoria_pos_boot()
        if rm:
            if rm.get("evento_id"):
                self.txt_console.append(f">>> [MEMÓRIA] {rm['status']}.")
                QMessageBox.information(self, "Resultado do Teste de Memória",
                                        f"Teste de memória: {rm['status']} (evento Windows {rm['evento_id']}).\n\n{rm.get('mensagem', '')}")
            elif rm.get("aguardando_reinicio"):
                self.txt_console.append(">>> [MEMÓRIA] O diagnóstico ainda não foi executado; aguardando reinicialização.")
            elif rm.get("resultado_indisponivel"):
                self.txt_console.append(">>> [MEMÓRIA] Resultado não localizado; acompanhamento encerrado.")
                QMessageBox.warning(self, "Resultado do Teste de Memória Não Localizado",
                                    "O Windows não registrou um resultado do Diagnóstico de Memória após a reinicialização. "
                                    "O CRT_Assist encerrou a espera automática.\n\nO teste não foi confirmado. "
                                    "Inicie uma nova verificação pelo botão de Diagnóstico de Memória.")
            self.atualizar_tabela_diagnostico()

        chk = obter_estado()["rotinas"].get("chkdsk")
        if not chk or chk["status"] != "agendado":
            return

        evento = consultar_resultado_chkdsk_windows(chk.get("em"))
        if evento:
            self.txt_console.append(">>> [OK] Resultado do CHKDSK localizado no log do Windows (Wininit).")
            registrar_log("CHKDSK confirmado automaticamente pelo evento Wininit 1001.")
            QMessageBox.information(self, "Resultado do CHKDSK", (evento.get("mensagem") or "")[:1200])
            confirmado = True
        else:
            confirmado = QMessageBox.question(
                self, "Validação de Reparo - CRT_Assist",
                "O computador passou pela reinicialização agendada, mas o resultado do CHKDSK não foi localizado "
                "automaticamente no log do Windows.\n\nVocê confirmou visualmente que a checagem de disco foi "
                "executada antes do carregamento da área de trabalho?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes
            if confirmado:
                registrar_log("CHKDSK confirmado visualmente pelo operador técnico.")

        if confirmado:
            registrar_resultado_rotina("chkdsk", "verificado", chk.get("codigo"))
            self.txt_console.append(">>> [OK] Varredura de disco confirmada.")
            self.atualizar_tabela_diagnostico()
            self.atualizar_workflow()
        else:
            self.txt_console.append(">>> [AVISO] Operação pós-reboot não pôde ser validada nesta sessão.")

    # ---------- ABA 3: REPAROS ----------
    def construir_tela_reparos_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(20)
        layout.addWidget(self._rotulo("Módulo: Central de Reparos Rápidos", "Titulo"))

        grade = QGridLayout()
        grade.setSpacing(15)
        rapidos = [r for r in ROTINAS.values() if r.painel == "reparos"]
        for i, rotina in enumerate(rapidos):
            if i == len(rapidos) - 1 and i % 2 == 0:
                grade.addWidget(self._novo_botao_rotina(rotina), i // 2, 0, 1, 2)
            else:
                grade.addWidget(self._novo_botao_rotina(rotina), i // 2, i % 2)
        layout.addLayout(grade)

        self.txt_reparos_log = QTextEdit()
        self.txt_reparos_log.setObjectName("LogReparos")
        self.txt_reparos_log.setReadOnly(True)
        self.txt_reparos_log.setText(">>> Aguardando acionamento das rotinas de correção expressa...")
        layout.addWidget(self.txt_reparos_log)
        layout.addStretch()
        self.abas_sistema.addWidget(widget)

    # ---------- ABA 4: RELATÓRIOS ----------
    def construir_tela_relatorios_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)
        layout.addWidget(self._rotulo("Módulo: Central de Relatórios Técnicos e Evidências", "Titulo"))

        topo = QHBoxLayout()
        self.lbl_arquivos_status = self._rotulo("Buscando relatórios gerados nesta sessão...", "Subtexto")
        self.btn_compilar_relatorio = QPushButton("📄 Compilar Relatório Final (.PDF Timbrado)")
        self.btn_compilar_relatorio.setProperty("type", "Sucesso")
        self.btn_compilar_relatorio.clicked.connect(self.acao_compilar_relatorio_final)
        self.btn_abrir_pasta_relatorios = QPushButton("📂 Abrir Pasta de Relatórios")
        self.btn_abrir_pasta_relatorios.setProperty("type", "Neutro")
        self.btn_abrir_pasta_relatorios.setStyleSheet("margin-top: 0px;")
        self.btn_abrir_pasta_relatorios.setToolTip(PASTA_RELATORIOS_EMITIDOS)
        self.btn_abrir_pasta_relatorios.clicked.connect(self.acao_abrir_pasta_relatorios)
        topo.addWidget(self.lbl_arquivos_status)
        topo.addStretch()
        topo.addWidget(self.btn_abrir_pasta_relatorios)
        topo.addWidget(self.btn_compilar_relatorio)
        layout.addLayout(topo)

        self.txt_preview_relatorio = QTextEdit()
        self.txt_preview_relatorio.setObjectName("PreviewEdit")
        self.txt_preview_relatorio.setReadOnly(True)
        layout.addWidget(self.txt_preview_relatorio)
        self.abas_sistema.addWidget(widget)

    def acao_compilar_relatorio_final(self):
        if not self.inventario:
            QMessageBox.information(self, "Inventário em andamento",
                                    "O inventário da estação ainda está sendo coletado. Aguarde alguns segundos e tente novamente.")
            return
        try:
            gerar_pdf_institucional_dinamico(self.inventario)
            registrar_log("Relatório final compilado.")
            pasta, pdf = exportar_atendimento_para_documentos(self.inventario)
            registrar_log(f"Relatório e dados do atendimento exportados para: {pasta}")
            # Reexporta o log para incluir as duas linhas acima.
            shutil.copy2(ARQUIVO_LOG_AUDITORIA, os.path.join(pasta, "auditoria_sistema.log"))
            marcar_relatorio_emitido(pasta)  # ao reabrir o app, inicia o próximo atendimento
            self.ultima_pasta_exportada = pasta
            self.atualizar_aba_relatorios()

            caixa = QMessageBox(self)
            caixa.setIcon(QMessageBox.Icon.Information)
            caixa.setWindowTitle("Relatório emitido — CRT-RJ")
            caixa.setText("Relatório técnico emitido com sucesso.")
            caixa.setInformativeText(
                f"Os arquivos do atendimento foram salvos em:\n{pasta}\n\n"
                f"• {os.path.basename(pdf)}\n• dados_atendimento.json\n• auditoria_sistema.log")
            btn_pasta = caixa.addButton("Abrir pasta", QMessageBox.ButtonRole.ActionRole)
            btn_pdf = caixa.addButton("Abrir PDF", QMessageBox.ButtonRole.ActionRole)
            btn_proximo = caixa.addButton("Iniciar próximo atendimento", QMessageBox.ButtonRole.AcceptRole)
            caixa.addButton("Fechar", QMessageBox.ButtonRole.RejectRole)
            caixa.setDefaultButton(btn_proximo)
            caixa.exec()
            if caixa.clickedButton() is btn_pasta:
                abrir_no_explorer(pasta)
            elif caixa.clickedButton() is btn_pdf:
                abrir_no_explorer(pdf)
            elif caixa.clickedButton() is btn_proximo:
                self._iniciar_proximo_atendimento()
        except Exception as e:
            registrar_log(f"Falha na compilação do relatório final: {e}")
            QMessageBox.critical(self, "Falha do Motor",
                                 f"Não foi possível gerar o relatório.\n\nErro: {e}\n\n"
                                 f"Nenhum arquivo antigo foi reaproveitado — um PDF visto antes NÃO reflete esta tentativa."
                                 f"\n\nDetalhe técnico:\n{traceback.format_exc()[-800:]}")

    def acao_abrir_pasta_relatorios(self):
        pasta = getattr(self, "ultima_pasta_exportada", None) or PASTA_RELATORIOS_EMITIDOS
        os.makedirs(pasta, exist_ok=True)
        if not abrir_no_explorer(pasta):
            QMessageBox.information(self, "Pasta de relatórios", f"Abra manualmente:\n{pasta}")

    def atualizar_aba_relatorios(self):
        if not os.path.exists(ARQUIVO_PRE_DIAG):
            return
        texto = f"🟢 Arquivos da sessão ativos:\n - JSON: {ARQUIVO_PRE_DIAG}\n"
        if os.path.exists(ARQUIVO_PDF_FINAL):
            texto += f" - PDF Oficial Timbrado: {ARQUIVO_PDF_FINAL}\n"
        texto += f" - Relatórios emitidos em: {PASTA_RELATORIOS_EMITIDOS}"
        self.lbl_arquivos_status.setText(texto)
        conteudo = _ler_json(ARQUIVO_PRE_DIAG, None)
        if conteudo is not None:
            self.txt_preview_relatorio.setText(
                f"Espelhamento de Dados do Pré-Diagnóstico (.JSON):\n\n{json.dumps(conteudo, indent=4, ensure_ascii=False)}")

    # ---------- ABA 5: AUDITORIA ----------
    def construir_tela_auditoria_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)
        layout.addWidget(self._rotulo("Módulo: Painel Restrito de Auditoria", "TituloAlerta"))
        self.txt_auditoria_view = QTextEdit()
        self.txt_auditoria_view.setObjectName("LogAuditoria")
        self.txt_auditoria_view.setReadOnly(True)
        layout.addWidget(self.txt_auditoria_view)
        self.abas_sistema.addWidget(widget)

    def atualizar_aba_auditoria(self):
        log = ler_log_auditoria()
        r = verificar_integridade_log(log)
        selo = "🛡️ TRILHA " + descrever_integridade_log(r) if r["integra"] else "⚠️ TRILHA " + descrever_integridade_log(r)
        self.txt_auditoria_view.setText(selo + "\n" + "=" * 90 + "\n" + log)

    # ---------- ABA 6: BIBLIOTECA (CRUD) ----------
    def construir_tela_biblioteca_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)
        layout.addWidget(self._rotulo("Módulo: Biblioteca Técnica Institucional (CRUD)", "Titulo"))

        barra = QHBoxLayout()
        for texto, acao in (("➕ Novo", self.crud_novo), ("✏️ Editar", self.crud_editar), ("🗑️ Excluir", self.crud_excluir)):
            b = QPushButton(texto)
            b.setProperty("type", "ActionBtn")
            b.clicked.connect(acao)
            barra.addWidget(b)
        barra.addStretch()
        layout.addLayout(barra)

        self.table_crud = QTableWidget(0, 3)
        self.table_crud.setHorizontalHeaderLabels(["ID Manual", "Procedimento Técnico", "Setor Alvo"])
        self.table_crud.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table_crud.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table_crud.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        cab = self.table_crud.horizontalHeader()
        cab.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        cab.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        cab.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table_crud.doubleClicked.connect(lambda _: self.crud_editar())
        layout.addWidget(self.table_crud)
        self.abas_sistema.addWidget(widget)

    def atualizar_tabela_crud(self):
        manuais = carregar_biblioteca()
        self.table_crud.setRowCount(len(manuais))
        for i, m in enumerate(manuais):
            for j, chave in enumerate(("id", "procedimento", "setor")):
                self.table_crud.setItem(i, j, QTableWidgetItem(m.get(chave, "")))

    def _linha_crud_selecionada(self):
        linha = self.table_crud.currentRow()
        if linha < 0:
            QMessageBox.information(self, "Seleção necessária", "Selecione um procedimento na tabela.")
            return None
        return linha

    def crud_novo(self):
        dlg = DialogoProcedimento(self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        novo, manuais = dlg.dados(), carregar_biblioteca()
        if any(m["id"].lower() == novo["id"].lower() for m in manuais):
            QMessageBox.warning(self, "ID duplicado", f"Já existe um procedimento com o ID {novo['id']}.")
            return
        manuais.append(novo)
        if salvar_biblioteca(manuais):
            registrar_log(f"Biblioteca: procedimento {novo['id']} criado.")
        self.atualizar_tabela_crud()

    def crud_editar(self):
        linha = self._linha_crud_selecionada()
        if linha is None:
            return
        manuais = carregar_biblioteca()
        dlg = DialogoProcedimento(self, manuais[linha])
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        editado = dlg.dados()
        if any(i != linha and m["id"].lower() == editado["id"].lower() for i, m in enumerate(manuais)):
            QMessageBox.warning(self, "ID duplicado", f"Já existe um procedimento com o ID {editado['id']}.")
            return
        manuais[linha] = editado
        if salvar_biblioteca(manuais):
            registrar_log(f"Biblioteca: procedimento {editado['id']} editado.")
        self.atualizar_tabela_crud()

    def crud_excluir(self):
        linha = self._linha_crud_selecionada()
        if linha is None:
            return
        manuais = carregar_biblioteca()
        alvo = manuais[linha]
        if QMessageBox.question(self, "Confirmar exclusão", f"Excluir o procedimento {alvo['id']}?",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        del manuais[linha]
        if salvar_biblioteca(manuais):
            registrar_log(f"Biblioteca: procedimento {alvo['id']} excluído.")
        self.atualizar_tabela_crud()

    # ---------- execução de rotinas ----------
    def _definir_ocupado(self, ocupado):
        self._ocupado = ocupado
        for botao in self.botoes_comando:
            botao.setEnabled(not ocupado)

    # ---------- Limpeza do sistema: análise -> prévia -> execução ----------
    def _preparar_limpeza(self):
        self._definir_ocupado(True)
        self._timer_ocultar.stop()
        self.txt_console.append(f"\n>>> [{datetime.now().strftime('%H:%M:%S')}] Analisando espaço recuperável por categoria...")
        self._iniciar_barra("Analisando espaço recuperável (nada é apagado nesta etapa)")
        self._worker_analise = AnaliseLimpezaWorker()
        self._worker_analise.pronto.connect(self._limpeza_analisada)
        self._worker_analise.start()

    def _limpeza_analisada(self, perfil, analise):
        self._encerrar_barra("Análise concluída")
        self._definir_ocupado(False)
        self._timer_ocultar.start(500)
        if perfil.get("origem") != "explorer":
            self.txt_console.append("⚠️ Usuário logado não identificado; a limpeza usará o perfil da conta em execução.")
        dlg = DialogoLimpeza(self, perfil, analise)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            registrar_log("Limpeza do sistema: técnico cancelou após a análise prévia.")
            self.txt_console.append(">>> Limpeza do sistema cancelada pelo técnico.")
            return
        escolhidas = dlg.selecionadas()
        registrar_log("Limpeza do sistema: usuário-alvo " + str(perfil.get("usuario")) + "; categorias confirmadas: "
                      + ", ".join(f"{limpeza.CATEGORIAS_POR_CHAVE[c].titulo} (~{limpeza.formatar_bytes(analise.get(c, {}).get('bytes'))})"
                                  for c in escolhidas))
        self.executar_rotina("temp", selecao_limpeza=(escolhidas, perfil))

    # ---------- WinGet: lista primeiro, instala só após confirmação ----------
    def _preparar_winget(self):
        """Antes de atualizar, mostra ao técnico o que será instalado. Evita que
        'upgrade --all' (como administrador) troque versões de softwares críticos
        sem que ninguém tenha visto a lista."""
        self._definir_ocupado(True)
        self._timer_ocultar.stop()
        self.txt_console.append(f"\n>>> [{datetime.now().strftime('%H:%M:%S')}] Consultando atualizações disponíveis (WinGet)...")
        self._iniciar_barra("Consultando atualizações disponíveis (WinGet)")
        self.worker = CmdWorker("winget_lista", "winget upgrade --accept-source-agreements --disable-interactivity")
        self.worker.output_signal.connect(self.receber_saida_normal_terminal)
        self.worker.progress_signal.connect(self._receber_progresso)
        self.worker.etapa_signal.connect(self._receber_etapa)
        self.worker.finished_signal.connect(self._winget_lista_pronta)
        self.worker.start()

    def _winget_lista_pronta(self, _chave, codigo):
        assert self.worker is not None
        lista = "\n".join(self.worker.saida).strip()
        self._encerrar_barra("Consulta de atualizações concluída")
        self._definir_ocupado(False)
        self._timer_ocultar.start(1500)
        if codigo == -1 and not lista:
            registrar_log("WinGet: consulta de atualizações não pôde ser executada.")
            QMessageBox.warning(self, "WinGet indisponível", "Não foi possível consultar as atualizações nesta estação.")
            return
        registrar_log("WinGet: atualizações listadas para conferência do técnico: "
                      + (" | ".join(l.strip() for l in lista.splitlines() if l.strip())[:3000] or "(nenhuma)"))
        dlg = QDialog(self)
        dlg.setWindowTitle("Confirmar atualização de softwares — CRT-RJ")
        dlg.setMinimumSize(760, 460)
        lay = QVBoxLayout(dlg)
        aviso = QLabel("Os pacotes abaixo serão atualizados com privilégios de administrador.\n"
                       "Confira se nenhum sistema da estação depende de uma versão específica "
                       "(ex.: Java, clientes de banco, certificado digital) antes de prosseguir.")
        aviso.setWordWrap(True)
        lay.addWidget(aviso)
        txt = QTextEdit()
        txt.setReadOnly(True)
        txt.setObjectName("LogAuditoria")
        txt.setPlainText(lista or "Nenhuma atualização disponível.")
        lay.addWidget(txt)
        botoes = QDialogButtonBox()
        btn_ok = botoes.addButton("Atualizar os pacotes listados", QDialogButtonBox.ButtonRole.AcceptRole)
        botoes.addButton("Cancelar", QDialogButtonBox.ButtonRole.RejectRole)
        botoes.accepted.connect(dlg.accept)
        botoes.rejected.connect(dlg.reject)
        btn_ok.setEnabled(bool(lista))
        lay.addWidget(botoes)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            registrar_log("WinGet: técnico conferiu a lista e CONFIRMOU a atualização.")
            self.executar_rotina("winget", confirmado=True)
        else:
            registrar_log("WinGet: técnico CANCELOU a atualização após conferir a lista.")
            self.txt_console.append(">>> Atualização de softwares cancelada pelo técnico.")

    def executar_rotina(self, chave, confirmado=False, selecao_limpeza=None):
        if self._ocupado:
            return
        if chave == "winget" and not confirmado:
            self._preparar_winget()
            return
        if chave == "temp" and selecao_limpeza is None:
            self._preparar_limpeza()
            return
        rotina = ROTINAS[chave]
        self._definir_ocupado(True)
        self._timer_ocultar.stop()
        registrar_log(f"Rotina iniciada: '{rotina.comando}'")
        self.txt_console.append(f"\n>>> [{datetime.now().strftime('%H:%M:%S')}] Executando rotina: {rotina.comando}")
        # Tempo restante só onde o percentual vem da própria ferramenta (SFC/DISM).
        self._iniciar_barra(rotina.mensagem.rstrip(". "), estimar_restante=chave in ("sfc", "dism"))

        if chave == "temp":
            assert selecao_limpeza is not None  # garantido pelo desvio para _preparar_limpeza
            categorias, perfil = selecao_limpeza
            self.worker = LimpezaSistemaWorker(chave, categorias, perfil)
        else:
            self.worker = CmdWorker(chave, rotina.comando, rotina.confirmar)
        self.worker.output_signal.connect(self.receber_saida_normal_terminal)
        self.worker.progress_signal.connect(self._receber_progresso)
        self.worker.etapa_signal.connect(self._receber_etapa)
        self.worker.finished_signal.connect(self.finalizar_processo_worker)
        self.worker.start()

    def receber_saida_normal_terminal(self, texto):
        self.txt_console.append(texto)
        self.txt_reparos_log.append(texto)

    def finalizar_processo_worker(self, chave, codigo):
        rotina = ROTINAS[chave]
        worker = self.worker
        assert worker is not None
        if isinstance(worker, LimpezaSistemaWorker) and worker.resultado:
            salvar_resultado_limpeza(worker.resultado)
        status = rotina.avaliar(codigo, "\n".join(worker.saida))
        registrar_resultado_rotina(chave, status, codigo)

        mensagens = {
            "ok": ">>> Operação finalizada com sucesso.",
            "agendado": ">>> Varredura agendada para o próximo boot. Use o Reboot Assistido para validar o resultado.",
            "falha": f">>> ❌ A rotina terminou com FALHA (código de saída {codigo}). Consulte a saída acima e o log de auditoria.",
        }
        self.txt_console.append(mensagens[status])
        self.txt_reparos_log.append(mensagens[status])
        self._encerrar_barra(f"{'Concluído' if status != 'falha' else 'Falhou'}: {rotina.comando}")
        registrar_log(f"Duração da rotina '{rotina.comando}': {formatar_duracao(self.progresso.decorrido())}")

        self._definir_ocupado(False)
        self._timer_ocultar.start(6000)
        self.atualizar_workflow()
        self.atualizar_tabela_diagnostico()

    # ---------- barra de progresso ----------
    def _iniciar_barra(self, etapa, estimar_restante=False):
        self.progresso.iniciar(etapa, estimar_restante)
        self.pbar_comando_real.setRange(0, 0)  # "ocupado" até chegar um percentual real
        self.pbar_comando_real.setVisible(True)
        self.lbl_progress_status.setText(self.progresso.texto())
        self._timer_progresso.start(1000)

    def _receber_progresso(self, valor):
        exibir = self.progresso.atualizar(valor)
        if exibir is None:
            return
        if self.pbar_comando_real.maximum() == 0:
            self.pbar_comando_real.setRange(0, 100)
        self.pbar_comando_real.setValue(exibir)
        self.lbl_progress_status.setText(self.progresso.texto())

    def _receber_etapa(self, texto):
        self.progresso.definir_etapa(texto)
        self.lbl_progress_status.setText(self.progresso.texto())

    def _tick_progresso(self):
        self.lbl_progress_status.setText(self.progresso.texto())

    def _encerrar_barra(self, texto_final):
        self._timer_progresso.stop()
        duracao = formatar_duracao(self.progresso.decorrido())
        self.progresso.concluir()
        self.pbar_comando_real.setRange(0, 100)
        self.pbar_comando_real.setValue(100)
        self.lbl_progress_status.setText(f"{texto_final}  •  duração {duracao}")

    def _ocultar_progresso(self):
        self._timer_progresso.stop()
        self.pbar_comando_real.setVisible(False)
        self.lbl_progress_status.setText("Aguardando execução de rotinas...")

    def acao_reboot_automatizado(self):
        if obter_estado()["rotinas"].get("chkdsk", {}).get("status") != "agendado":
            QMessageBox.warning(self, "Aviso CRT-RJ",
                                "O chkdsk ainda não foi agendado com sucesso!\nPrimeiro agende o chkdsk pelo painel "
                                "e depois utilize a função de Reboot Assistido.")
            return
        if QMessageBox.question(
                self, "Persistência de Suporte - CRT-RJ",
                "O computador será reiniciado em 5 segundos para execução das rotinas de boot.\n\n"
                "Assim que o Windows retornar ao desktop, esta ferramenta abrirá sozinha (solicitando "
                "permissão de administrador) para checar o novo estado.\n\nDeseja prosseguir?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        if agendar_abertura_pos_reboot():
            QApplication.quit()
        else:
            QMessageBox.critical(self, "Falha", "Não foi possível agendar a reinicialização assistida.")

    def acao_resetar_sistema_atendimento(self):
        aviso_pdf = "" if os.path.exists(ARQUIVO_PDF_FINAL) else "\n⚠️ O relatório PDF desta sessão ainda NÃO foi compilado.\n"
        if self._ocupado:
            QMessageBox.warning(self, "Rotina em andamento", "Aguarde o término da rotina em execução.")
            return
        if QMessageBox.question(
                self, "Confirmação CRT-RJ",
                f"Deseja finalizar a sessão e iniciar um novo atendimento?{aviso_pdf}\n"
                f"A sessão atual será ARQUIVADA em:\n{PASTA_HISTORICO}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self._iniciar_proximo_atendimento()

    def _iniciar_proximo_atendimento(self):
        """Arquiva a sessão atual, avança o contador e prepara a tela (sem perguntar)."""
        if not finalizar_e_resetar_sessao_local():
            QMessageBox.critical(self, "Falha", "Não foi possível arquivar/limpar a sessão. Nada foi apagado.")
            return

        self.aviso_abertura = None
        self.txt_console.clear()
        self.txt_reparos_log.setText(">>> Aguardando acionamento das rotinas de correção expressa...")
        self.ultimo_resultado_bateria = None
        self.ultima_pasta_exportada = None
        self.inventario = {}
        self.lbl_bateria_resultado.setText("Diagnóstico ainda não executado nesta sessão. Clique em "
                                           "\"Executar Verificação de Bateria\" para gerar o relatório nativo do Windows.")
        self.lbl_sessao.setText(f"Sessão ID: {obter_estado()['sessao_id']}")
        self.atualizar_workflow()
        self.atualizar_tabela_diagnostico()
        self.iniciar_coleta_inventario()
        self.atualizar_aba_relatorios()
        self.navegar(0)
        QMessageBox.information(self, "Sucesso", "Sessão arquivada e finalizada.\n\n"
                                f"Novo atendimento iniciado: {obter_estado()['sessao_id']}")

    # ---------- logo e telemetria ----------
    def carregar_logo_local(self):
        caminho = localizar_arquivo_logo()
        pix = QPixmap(caminho) if caminho else None
        if pix and not pix.isNull():
            self.lbl_logo_img.setPixmap(pix.scaled(200, 70, Qt.AspectRatioMode.KeepAspectRatio,
                                                   Qt.TransformationMode.SmoothTransformation))
        else:
            self.lbl_logo_img.setText("CRT-RJ")
            self.lbl_logo_img.setStyleSheet("margin: 10px 0px 20px 0px; padding: 6px; border: none; "
                                            "font-size: 22px; font-weight: 800; color: #3B82F6; letter-spacing: 1px;")

    def inicializar_telemetria(self):
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.atualizar_status_real)
        self.timer.start(1500)

    def atualizar_status_real(self):
        try:
            cpu = cast(float, psutil.cpu_percent())  # sem percpu=True: sempre um número
            ram = psutil.virtual_memory().percent
            self.lbl_cpu_text.setText(f"Consumo CPU: {cpu}%")
            self.pbar_cpu.setValue(int(cpu))
            self.lbl_ram_text.setText(f"Consumo Memória RAM: {ram}%")
            self.pbar_ram.setValue(int(ram))

            ler_sensores = getattr(psutil, "sensors_temperatures", None)  # inexistente no Windows
            temps = ler_sensores() if ler_sensores else None
            leitura = None
            if temps:
                for chave in ("coretemp", "cpu_thermal", "acpitz"):
                    if temps.get(chave):
                        leitura = temps[chave][0].current
                        break
                if leitura is None:
                    leitura = next((v[0].current for v in temps.values() if v), None)
            if leitura is not None:
                self.lbl_temp_info.setText(f"🌡️ Temperatura de Operação: {leitura:.0f}°C")
            self.lbl_temp_info.setVisible(leitura is not None)
        except Exception as e:
            _stderr(f"Falha na telemetria: {e}")


# =====================================================================
# EXECUÇÃO
# =====================================================================
def _reexecutar_como_administrador():
    """Relança o app com UAC, preservando e re-aspeando os argumentos."""
    caminho = os.path.abspath(sys.argv[0])
    try:
        if caminho.endswith(".py"):
            ctypes.windll.shell32.ShellExecuteW(
                None, "runas", sys.executable, subprocess.list2cmdline([caminho] + sys.argv[1:]), None, 1)
        else:
            ctypes.windll.shell32.ShellExecuteW(
                None, "runas", caminho, subprocess.list2cmdline(sys.argv[1:]), None, 1)
    except Exception as e:
        _stderr(f"Falha ao solicitar elevação: {e}")


if __name__ == "__main__":
    inicializar_pasta_sig()
    if not usuario_e_administrador():
        _reexecutar_como_administrador()
        sys.exit(0)

    # Pós-reboot continua a MESMA sessão; nos demais casos, uma sessão concluída
    # ou de outra estação é arquivada e a próxima numeração é aberta.
    aviso_novo_atendimento = None
    if "--post-reboot" not in sys.argv:
        aviso_novo_atendimento = iniciar_novo_atendimento_se_necessario()

    # Segurança: cópia de continuidade e retenção de dados pessoais (LGPD).
    if EXECUTANDO_DA_COPIA_PROTEGIDA:
        agendar_remocao_copia_protegida()
    else:
        remover_copia_protegida_residual()
    limpar_historico_antigo()

    app = QApplication(sys.argv)
    ocultar_janela_console()
    janela = CRT_Assist_App()
    if PENDRIVE_AUSENTE_NO_POS_REBOOT:
        QTimer.singleShot(800, lambda: QMessageBox.warning(
            janela, "Pendrive não encontrado — CRT-RJ",
            f"A pasta de trabalho do atendimento não foi encontrada:\n{_DADOS_ARGUMENTO}\n\n"
            "Conecte o pendrive usado antes da reinicialização e abra o CRT_Assist por ele para "
            "concluir a validação pós-reboot."))
    if aviso_novo_atendimento:
        aviso = aviso_novo_atendimento
        janela.aviso_abertura = aviso
        QTimer.singleShot(600, lambda: QMessageBox.information(
            janela, "Novo atendimento — CRT-RJ", aviso))
    janela.show()
    sys.exit(app.exec())