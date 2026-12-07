"""
CRT_Assist — Motor de limpeza do sistema por categorias.

Princípios de segurança (o app roda como ADMINISTRADOR):
  * Pastas-alvo vêm de locais confiáveis (registro HKLM, variáveis do sistema),
    nunca do ambiente do usuário, que ele mesmo pode manipular.
  * Nenhum componente do caminho-alvo pode ser link simbólico/junção, e a
    varredura não entra em links: impede que uma junção plantada leve a
    exclusão privilegiada para C:\\Windows ou Program Files.
  * Cada exclusão é revalidada: o caminho real precisa estar dentro da pasta-alvo.
  * Filtro de idade: arquivos recentes (instaladores em andamento, programas
    abertos) são preservados.
  * Prefetch é deliberadamente EXCLUÍDO: o Windows usa a pasta para acelerar a
    inicialização e a abertura de programas; apagá-la deixa a máquina mais lenta.
"""
import ctypes
import fnmatch
import os
import shutil
import time
from collections.abc import Callable
from ctypes import wintypes
from dataclasses import dataclass

import psutil

try:
    import winreg
except ImportError:  # desenvolvimento fora do Windows
    winreg = None

_ATRIBUTO_REPARSE = 0x400  # FILE_ATTRIBUTE_REPARSE_POINT


# =====================================================================
# PROTEÇÕES DE SISTEMA DE ARQUIVOS
# =====================================================================
def eh_ponto_de_reparse(caminho):
    try:
        st = os.lstat(caminho)
    except OSError:
        return True  # na dúvida, não toca
    return bool(getattr(st, "st_file_attributes", 0) & _ATRIBUTO_REPARSE) or os.path.islink(caminho)


def dentro_de(raiz_real, caminho):
    try:
        real = os.path.normcase(os.path.realpath(caminho))
        return os.path.commonpath([raiz_real, real]) == raiz_real and real != raiz_real
    except (OSError, ValueError):
        return False


def caminho_sem_reparse(alvo, base):
    """True se `alvo` existe e nenhum componente entre `base` (inclusive) e `alvo`
    é link/junção. Ex.: o usuário poderia trocar a própria pasta AppData\\Local\\Temp
    por uma junção para C:\\Windows."""
    alvo, base = os.path.abspath(alvo), os.path.abspath(base)
    if not os.path.isdir(alvo):
        return False
    try:
        if os.path.commonpath([os.path.normcase(base), os.path.normcase(alvo)]) != os.path.normcase(base):
            return False
    except ValueError:
        return False
    atual = alvo
    while True:
        if eh_ponto_de_reparse(atual):
            return False
        if os.path.normcase(atual) == os.path.normcase(base):
            return True
        pai = os.path.dirname(atual)
        if pai == atual:
            return False
        atual = pai


def mapear_seguro(pasta, idade_min_horas=0, padrao=None, ignorar=("desktop.ini",)):
    """Arquivos elegíveis sob `pasta`, sem entrar em links/junções.
    Retorna (arquivos[(caminho, tamanho)], subpastas, links_ignorados, recentes_preservados)."""
    limite = time.time() - idade_min_horas * 3600
    arquivos, pastas, ignorados, recentes = [], [], 0, 0
    pendentes = [pasta]
    while pendentes:
        atual = pendentes.pop()
        try:
            entradas = list(os.scandir(atual))
        except OSError:
            continue
        for e in entradas:
            try:
                if eh_ponto_de_reparse(e.path):
                    ignorados += 1
                elif e.is_dir(follow_symlinks=False):
                    if padrao is None:  # com padrão de nome, só o nível da pasta-alvo
                        pastas.append(e.path)
                        pendentes.append(e.path)
                elif e.is_file(follow_symlinks=False):
                    if e.name.lower() in ignorar or (padrao and not fnmatch.fnmatch(e.name.lower(), padrao)):
                        continue
                    st = e.stat(follow_symlinks=False)
                    if idade_min_horas and st.st_mtime > limite:
                        recentes += 1
                        continue
                    arquivos.append((e.path, st.st_size))
            except OSError:
                continue
    return arquivos, pastas, ignorados, recentes


def apagar_seguro(pasta, idade_min_horas=0, padrao=None, ao_progresso=None):
    """Apaga os arquivos elegíveis com revalidação individual. Retorna contadores."""
    raiz_real = os.path.normcase(os.path.realpath(pasta))
    arquivos, pastas, ignorados, recentes = mapear_seguro(pasta, idade_min_horas, padrao)
    r = {"liberado": 0, "removidos": 0, "em_uso": 0, "links_ignorados": ignorados, "recentes": recentes}
    for i, (caminho, tamanho) in enumerate(arquivos, 1):
        try:
            if eh_ponto_de_reparse(caminho) or not dentro_de(raiz_real, caminho):
                r["links_ignorados"] += 1
                continue
            os.remove(caminho)
            r["removidos"] += 1
            r["liberado"] += tamanho
        except OSError:
            r["em_uso"] += 1
        if ao_progresso and (i % 25 == 0 or i == len(arquivos)):
            ao_progresso(i / max(1, len(arquivos)))
    for sub in sorted(pastas, key=len, reverse=True):
        try:
            if not eh_ponto_de_reparse(sub) and dentro_de(raiz_real, sub):
                os.rmdir(sub)  # só remove se ficou vazia
        except OSError:
            pass
    return r


# =====================================================================
# USUÁRIO LOGADO NA ESTAÇÃO (não a conta que aprovou o UAC)
# =====================================================================
_RAIZ_PERFIS = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList"


def _sessao_do_processo(pid):
    sessao = wintypes.DWORD()
    if ctypes.windll.kernel32.ProcessIdToSessionId(pid, ctypes.byref(sessao)):
        return sessao.value
    return None


def _sid_da_conta(conta):
    advapi32, kernel32 = ctypes.windll.advapi32, ctypes.windll.kernel32
    sid = ctypes.create_string_buffer(256)
    tam_sid, tam_dom, uso = wintypes.DWORD(256), wintypes.DWORD(256), wintypes.DWORD()
    dominio = ctypes.create_unicode_buffer(256)
    if not advapi32.LookupAccountNameW(None, conta, sid, ctypes.byref(tam_sid), dominio,
                                       ctypes.byref(tam_dom), ctypes.byref(uso)):
        return None
    texto = wintypes.LPWSTR()
    if not advapi32.ConvertSidToStringSidW(sid, ctypes.byref(texto)):
        return None
    valor = texto.value
    kernel32.LocalFree(texto)
    return valor


def _perfil_do_sid(sid):
    """Pasta de perfil a partir do REGISTRO DO SISTEMA (HKLM), que o usuário comum não altera."""
    if winreg is None or not sid:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, rf"{_RAIZ_PERFIS}\{sid}") as chave:
            valor, _ = winreg.QueryValueEx(chave, "ProfileImagePath")
            return os.path.expandvars(valor)
    except OSError:
        return None


def obter_perfil_interativo():
    """Usuário dono do explorer.exe desta sessão de logon. Se o técnico aprovou o UAC
    com a própria conta, a limpeza ainda assim atinge o perfil de quem usa a máquina."""
    conta, origem = None, "processo"
    try:
        minha_sessao = _sessao_do_processo(os.getpid())
        for p in psutil.process_iter(["name", "pid"]):
            if (p.info["name"] or "").lower() == "explorer.exe" and _sessao_do_processo(p.info["pid"]) == minha_sessao:
                conta, origem = p.username(), "explorer"
                break
    except Exception:
        conta = None
    if not conta:
        conta = os.environ.get("USERNAME", "")
    sid = _sid_da_conta(conta) if conta else None
    perfil = _perfil_do_sid(sid)
    if not perfil:  # último recurso: perfil da própria conta do processo
        perfil, origem = os.path.expanduser("~"), "processo"
    return {
        "usuario": conta, "sid": sid, "perfil": perfil, "origem": origem,
        "temp": os.path.join(perfil, "AppData", "Local", "Temp"),
        "explorer_cache": os.path.join(perfil, "AppData", "Local", "Microsoft", "Windows", "Explorer"),
    }


# =====================================================================
# CATEGORIAS
# =====================================================================
@dataclass
class Categoria:
    chave: str
    titulo: str
    descricao: str
    marcada: bool = True
    aviso: str = ""                  # exige confirmação extra (ex.: Lixeira)
    tempo: str = "rápido"
    peso: float = 1.0                # fatia proporcional à duração típica na barra de progresso


CATEGORIAS: list[Categoria] = [
    Categoria("temp_usuario", "Temporários do usuário",
              "Pasta %TEMP% do usuário logado (arquivos com mais de 24 h).", peso=4),
    Categoria("temp_windows", "Temporários do Windows",
              "C:\\Windows\\Temp — sobras de instaladores e serviços (mais de 24 h)."),
    Categoria("windows_update", "Cache do Windows Update",
              "Pacotes já baixados em SoftwareDistribution\\Download. O serviço é parado e religado.",
              tempo="1–2 min", peso=6),
    Categoria("componentes", "Componentes antigos do Windows",
              "DISM /StartComponentCleanup: remove versões substituídas de atualizações. "
              "Tamanho apurado ao final.", tempo="5–15 min", peso=60),
    Categoria("otimizacao_entrega", "Otimização de Entrega",
              "Cópias de atualizações compartilhadas entre computadores (comando nativo do Windows).", peso=3),
    Categoria("relatorios_erro", "Relatórios de erro (WER)",
              "Despejos e relatórios de falhas antigos em ProgramData (mais de 24 h)."),
    Categoria("miniaturas", "Cache de miniaturas",
              "thumbcache_*.db do usuário logado; o Windows recria sozinho."),
    Categoria("lixeira", "Lixeira do usuário",
              "Esvazia DEFINITIVAMENTE a Lixeira do usuário logado em todas as unidades.",
              marcada=False, aviso="Os arquivos da Lixeira serão apagados definitivamente.", peso=2),
]
CATEGORIAS_POR_CHAVE = {c.chave: c for c in CATEGORIAS}

_PASTAS_WER = ("ReportArchive", "ReportQueue", "Temp")


def _raiz_sistema():
    return os.environ.get("SystemRoot") or r"C:\Windows"


def _alvos_de_pasta(chave, perfil):
    """[(pasta, base_confiável, idade_horas, padrão)] de cada categoria baseada em arquivos."""
    win = _raiz_sistema()
    programdata = os.environ.get("ProgramData") or r"C:\ProgramData"
    if chave == "temp_usuario":
        return [(perfil["temp"], perfil["perfil"], 24, None)]
    if chave == "temp_windows":
        return [(os.path.join(win, "Temp"), win, 24, None)]
    if chave == "windows_update":
        return [(os.path.join(win, "SoftwareDistribution", "Download"), win, 0, None)]
    if chave == "relatorios_erro":
        base = os.path.join(programdata, "Microsoft", "Windows", "WER")
        return [(os.path.join(base, p), programdata, 24, None) for p in _PASTAS_WER]
    if chave == "miniaturas":
        return [(perfil["explorer_cache"], perfil["perfil"], 0, "thumbcache_*.db")]
    if chave == "lixeira":
        if not perfil.get("sid"):
            return []
        alvos = []
        for part in psutil.disk_partitions(all=False):
            if "fixed" in (part.opts or ""):  # só discos internos (nunca o pendrive)
                raiz = part.mountpoint
                pasta = os.path.join(raiz, "$Recycle.Bin", perfil["sid"])
                alvos.append((pasta, raiz, 0, None))
        return alvos
    return []


@dataclass
class Ferramentas:
    """Executores fornecidos pelo app (com caminhos absolutos já validados)."""
    powershell: Callable[[str, int], tuple[int, str]]
    comando: Callable[..., int]   # dism(argumentos, dizer, ao_progresso)


def analisar(chaves, perfil, ferramentas):
    """Estimativa por categoria: {chave: {bytes, itens, estimavel, nota}}."""
    resultado = {}
    for chave in chaves:
        r = {"bytes": 0, "itens": 0, "estimavel": True, "nota": ""}
        if chave == "componentes":
            r.update(estimavel=False, nota="apurado ao final")
        elif chave == "otimizacao_entrega":
            _cod, saida = ferramentas.powershell(
                "(Get-DeliveryOptimizationStatus -ErrorAction SilentlyContinue | "
                "Measure-Object -Property FileSizeInCache -Sum).Sum", 30)
            try:
                r["bytes"] = int(float((saida or "0").strip() or 0))
            except ValueError:
                r.update(estimavel=False, nota="não informado pelo Windows")
        else:
            alvos = _alvos_de_pasta(chave, perfil)
            if not alvos:
                r.update(estimavel=False, nota="indisponível nesta estação")
            for pasta, base, idade, padrao in alvos:
                if not caminho_sem_reparse(pasta, base):
                    continue
                arquivos, _, _, _ = mapear_seguro(pasta, idade, padrao)
                r["bytes"] += sum(t for _, t in arquivos)
                r["itens"] += len(arquivos)
        resultado[chave] = r
    return resultado


def _livre_no_sistema():
    try:
        return shutil.disk_usage(os.path.splitdrive(_raiz_sistema())[0] + "\\").free
    except OSError:
        return None


def _fatias(chaves):
    """[(inicio, tamanho)] em pontos percentuais, proporcionais ao peso (duração típica)
    de cada categoria. Ex.: com DISM selecionado, ele ocupa a maior parte da barra."""
    pesos = [CATEGORIAS_POR_CHAVE[c].peso for c in chaves]
    soma = sum(pesos) or 1
    fatias, inicio = [], 0.0
    for p in pesos:
        tamanho = 100.0 * p / soma
        fatias.append((inicio, tamanho))
        inicio += tamanho
    return fatias


def executar(chaves, perfil, ferramentas, dizer, progresso, etapa=None):
    """Executa as categorias escolhidas. Retorna o relatório consolidado."""
    rel = {"usuario_alvo": perfil.get("usuario"), "origem_usuario": perfil.get("origem"),
           "livre_antes": _livre_no_sistema(), "categorias": {}}
    etapa = etapa or (lambda _texto: None)
    for n, (chave, (inicio, tamanho)) in enumerate(zip(chaves, _fatias(chaves))):
        cat = CATEGORIAS_POR_CHAVE[chave]
        avancar = lambda f, i=inicio, t=tamanho: progresso(int(i + max(0.0, min(1.0, f)) * t))
        etapa(f"Categoria {n + 1} de {len(chaves)}: {cat.titulo}")
        avancar(0.0)
        dizer(f"▶ {cat.titulo}...")
        r = {"liberado": 0, "removidos": 0, "em_uso": 0, "links_ignorados": 0, "recentes": 0, "status": "ok", "nota": ""}
        try:
            if chave == "componentes":
                antes = _livre_no_sistema()
                cod = ferramentas.comando(["/Online", "/Cleanup-Image", "/StartComponentCleanup"], dizer, avancar)
                depois = _livre_no_sistema()
                if antes is not None and depois is not None:
                    r["liberado"] = max(0, depois - antes)
                if cod != 0:
                    r.update(status="falha", nota=f"DISM retornou código {cod}")
            elif chave == "otimizacao_entrega":
                _, antes = ferramentas.powershell(
                    "(Get-DeliveryOptimizationStatus -ErrorAction SilentlyContinue | "
                    "Measure-Object -Property FileSizeInCache -Sum).Sum", 30)
                cod, saida = ferramentas.powershell("Delete-DeliveryOptimizationCache -Force -ErrorAction Stop", 120)
                if cod != 0:
                    r.update(status="falha", nota=(saida or "comando indisponível").strip()[:200])
                else:
                    try:
                        r["liberado"] = int(float((antes or "0").strip() or 0))
                    except ValueError:
                        pass
            else:
                parados = []
                if chave == "windows_update":
                    cod, saida = ferramentas.powershell(
                        "$p=@(); foreach($n in 'wuauserv','bits'){ $s=Get-Service $n -ErrorAction SilentlyContinue; "
                        "if($s -and $s.Status -eq 'Running'){ Stop-Service $n -Force -ErrorAction Stop; $p+=$n } }; "
                        "$p -join ','", 90)
                    if cod != 0:
                        raise RuntimeError("não foi possível parar o serviço do Windows Update; categoria ignorada")
                    parados = [s for s in (saida or "").strip().split(",") if s in ("wuauserv", "bits")]
                try:
                    alvos = _alvos_de_pasta(chave, perfil)
                    m = len(alvos)
                    for k, (pasta, base, idade, padrao) in enumerate(alvos):
                        # várias pastas na mesma categoria: o progresso soma, não reinicia
                        def sub(f, k=k, m=m, a=avancar):
                            a((k + f) / m)
                        if not caminho_sem_reparse(pasta, base):
                            if os.path.exists(pasta):
                                r["links_ignorados"] += 1
                                dizer(f"   🛡️ Pasta ignorada por segurança (link/junção no caminho): {pasta}")
                            continue
                        parcial = apagar_seguro(pasta, idade, padrao, sub)
                        for k in ("liberado", "removidos", "em_uso", "links_ignorados", "recentes"):
                            r[k] += parcial[k]
                finally:
                    if parados:  # religa exatamente o que estava rodando
                        ferramentas.powershell("Start-Service " + ",".join(parados) + " -ErrorAction SilentlyContinue", 60)
        except Exception as e:
            r.update(status="falha", nota=str(e)[:200])
        rel["categorias"][chave] = r
        dizer(f"   {_resumo(r)}")
        avancar(1.0)
    rel["livre_depois"] = _livre_no_sistema()
    rel["total_liberado"] = sum(c["liberado"] for c in rel["categorias"].values())
    return rel


def formatar_bytes(n) -> str:
    if n is None:
        return "—"
    for unidade in ("B", "KB", "MB", "GB"):
        if abs(n) < 1024:
            return f"{n:.1f} {unidade}" if unidade != "B" else f"{int(n)} B"
        n /= 1024
    return f"{n:.1f} TB"


def _resumo(r):
    if r["status"] == "falha":
        return f"❌ Falha: {r['nota']}"
    partes = [f"{formatar_bytes(r['liberado'])} liberados", f"{r['removidos']} item(ns) removido(s)"]
    if r["em_uso"]:
        partes.append(f"{r['em_uso']} em uso preservado(s)")
    if r["recentes"]:
        partes.append(f"{r['recentes']} recente(s) preservado(s)")
    if r["links_ignorados"]:
        partes.append(f"{r['links_ignorados']} link(s) ignorado(s)")
    return "✅ " + "; ".join(partes)
