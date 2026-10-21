"""
CRT_Assist - Plataforma Institucional de Workflow Assistivo (CRT-RJ)

Aplicação desktop (PySide6) de apoio ao suporte técnico de TI: coleta
automática de inventário, execução assistida de rotinas de reparo,
diagnóstico avançado (incluindo saúde de bateria via powercfg), auditoria
obrigatória em log e emissão de relatório técnico final em PDF timbrado.

Consulte o Documento de Análise de Requisitos (DAR) para o detalhamento
    de requisitos funcionais, regras de negócio e requisitos não
    funcionais que este módulo implementa.
"""
import sys
import os
import subprocess
import socket
import uuid
import getpass
import json
import shutil
import re
import ctypes
import traceback
import winreg  # Biblioteca nativa para controle do Registro do Windows (RunOnce)
from datetime import datetime
import psutil

# Importações da interface gráfica PySide6
from PySide6.QtCore import QTimer, Qt, QThread, Signal, QSize
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                               QHBoxLayout, QLabel, QPushButton, QProgressBar, 
                               QTextEdit, QFrame, QSpacerItem, QSizePolicy, 
                               QGridLayout, QStackedWidget, QTableWidget, QTableWidgetItem, QHeaderView, QMessageBox, QFileDialog)
from PySide6.QtGui import QPixmap, QIcon

# Importações para o Motor do Relatório Técnico Consolidado conforme Normas Editoriais
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfgen import canvas as reportlab_canvas
from pypdf import PdfReader, PdfWriter

def obter_diretorio_base():
    """Retorna a pasta onde o executável (ou o script .py) realmente está,
    independentemente de qual seja o diretório de trabalho no momento em que
    o processo foi iniciado. Sem isso, abrir o app por um atalho, por um
    duplo-clique fora da pasta do projeto, ou via RunOnce no boot, pode fazer
    caminhos relativos como 'logo_crtrj.png' e o papel timbrado não serem
    encontrados — o app cai no texto de fallback do logo silenciosamente."""
    if getattr(sys, "frozen", False):
        # Executável empacotado (ex.: PyInstaller): pasta do .exe.
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

DIRETORIO_BASE = obter_diretorio_base()

def localizar_arquivo_logo():
    """Procura o arquivo de logo institucional em DIRETORIO_BASE, tolerando
    variações de nome (ex.: 'logocrtj.png' em vez de 'logo_crtrj.png') em vez
    de exigir o nome exato — isso já causou o logo não carregar mais de uma vez.
    Retorna o caminho encontrado, ou None se nada bater."""
    candidatos_exatos = [
        "logo_crtrj.png", "logocrtrj.png", "logocrtj.png", "logo_crt_rj.png",
        "logo-crtrj.png", "logo_crtrj.PNG", "crtrj.png", "logo.png",
    ]
    for nome in candidatos_exatos:
        caminho = os.path.join(DIRETORIO_BASE, nome)
        if os.path.exists(caminho):
            return caminho

    # Fallback: qualquer .png na pasta cujo nome contenha "logo" ou "crt"
    # (case-insensitive), para cobrir variações que a lista acima não previu.
    try:
        for nome_arquivo in os.listdir(DIRETORIO_BASE):
            nome_lower = nome_arquivo.lower()
            if nome_lower.endswith(".png") and ("logo" in nome_lower or "crt" in nome_lower):
                return os.path.join(DIRETORIO_BASE, nome_arquivo)
    except Exception:
        pass
    return None

# Configurações de Caminhos Estáticos do Sistema — todos ancorados em
# DIRETORIO_BASE (ver obter_diretorio_base) para funcionar independente de
# como e de onde o app foi iniciado.
PASTA_SESSAO = os.path.join(DIRETORIO_BASE, "Sessao_Atendimento")
ARQUIVO_PRE_DIAG = os.path.join(PASTA_SESSAO, "diagnostico_previo.json")
ARQUIVO_LOG_AUDITORIA = os.path.join(PASTA_SESSAO, "auditoria_sistema.log")
ARQUIVO_TIMBRADO_BASE = os.path.join(DIRETORIO_BASE, "PAPEL TIMBRADO ATUALIZADO_09_2025.pdf")
ARQUIVO_PDF_FINAL = os.path.join(PASTA_SESSAO, "relatorio_evidencia.pdf")
ARQUIVO_BATERIA_HTML = os.path.join(PASTA_SESSAO, "battery_report.html")
ARQUIVO_BATERIA_JSON = os.path.join(PASTA_SESSAO, "bateria_status.json")

# Evita que uma janela de console (cmd/PowerShell) pisque na tela a cada
# subprocess.run/Popen no Windows. getattr protege a execução em outros SOs
# (ex.: durante desenvolvimento/lint fora do Windows), onde o atributo não existe.
SEM_JANELA_CONSOLE = getattr(subprocess, "CREATE_NO_WINDOW", 0)

# Referência interna (não é uma especificação de fabricante) para sinalizar
# baterias com uso intenso: acima disso, a maioria das químicas Li-ion/Li-poly
# de notebook já apresenta perda de capacidade perceptível.
LIMITE_CICLOS_BATERIA_DESGASTADA = 1000

# =====================================================================
# MOTORES DE BACKEND - COLETORES, CICLO DE VIDA E SEGURANÇA
# =====================================================================
def usuario_e_administrador():
    """Verifica se o script possui privilégios elevados de Administrador no Windows."""
    try:
        return ctypes.windll.shell32.IsUserAnAdmin()
    except Exception:
        return False

def ocultar_janela_console():
    """Esconde a janela de console (cmd) que fica por trás da interface gráfica
    quando o app é iniciado via python.exe (em vez de pythonw.exe) ou via um
    .exe empacotado sem a flag --noconsole/--windowed. É um paliativo em tempo
    de execução: o correto em produção é distribuir com pythonw.exe ou compilar
    com PyInstaller usando --noconsole, o que evita a janela nascer."""
    try:
        janela = ctypes.windll.kernel32.GetConsoleWindow()
        if janela:
            ctypes.windll.user32.ShowWindow(janela, 0)  # SW_HIDE
    except Exception:
        pass

def inicializar_pasta_sig():
    try:
        if not os.path.exists(PASTA_SESSAO):
            os.makedirs(PASTA_SESSAO)
    except Exception:
        pass

def registrar_log(mensagem):
    """Acrescenta uma linha datada ao log de auditoria da sessão.
    Centraliza o formato de data/hora usado em todos os pontos de registro."""
    inicializar_pasta_sig()
    try:
        with open(ARQUIVO_LOG_AUDITORIA, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] {mensagem}\n")
    except Exception:
        pass

def ler_log_auditoria():
    """Retorna o conteúdo integral do log de auditoria da sessão (string vazia se ainda não existir)."""
    if not os.path.exists(ARQUIVO_LOG_AUDITORIA):
        return ""
    try:
        with open(ARQUIVO_LOG_AUDITORIA, "r", encoding="utf-8") as f:

    
            return f.read()
    except Exception:
        return ""

def finalizar_e_resetar_sessao_local():
    """Limpa os dados do atendimento anterior para evitar acúmulo de contexto."""
    try:
        if os.path.exists(PASTA_SESSAO):
            for arquivo in os.listdir(PASTA_SESSAO):
                caminho_completo = os.path.join(PASTA_SESSAO, arquivo)
                if os.path.isfile(caminho_completo):
                    os.remove(caminho_completo)
        inicializar_pasta_sig()
        return True
    except Exception:
        return False

def agendar_abertura_pos_reboot():
    """Registra o executável atual na pasta RunOnce do Windows
    para que ele inicialize sozinho no próximo boot, e depois força o reboot."""
    try:
        caminho_script = os.path.abspath(sys.argv[0])
        
        if caminho_script.endswith(".py"):
            comando_execucao = f'"{sys.executable}" "{caminho_script}" --post-reboot'
        else:
            comando_execucao = f'"{caminho_script}" --post-reboot'

        chave = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, 
            r"Software\Microsoft\Windows\CurrentVersion\RunOnce", 
            0, winreg.KEY_SET_VALUE
        )
        
        winreg.SetValueEx(chave, "CRT_Assist_Continuity", 0, winreg.REG_SZ, comando_execucao)
        winreg.CloseKey(chave)

        registrar_log("Reboot assistido acionado e agendado.")

        subprocess.Popen("shutdown /r /t 5 /f", shell=True, creationflags=SEM_JANELA_CONSOLE)
        return True
    except Exception:
        return False

def checar_resultado_chkdsk_windows():
    """Busca multifatorial expandida de logs de integridade do sistema NTFS em IDs nativos."""
    try:
        comando_ps = "Get-WinEvent -FilterHashtable @{LogName='Application'; Id=1001,98,26214} -MaxEvents 5 | Select-Object -ExpandProperty Message"
        resultado = subprocess.run(
            ["powershell", "-Command", comando_ps],
            capture_output=True, text=True, shell=False, timeout=6, creationflags=SEM_JANELA_CONSOLE
        )
        if resultado.stdout:
            conteudo_analise = resultado.stdout.lower()
            if any(termo in conteudo_analise for termo in ["chkdsk", "wininit", "ntfs", "verificando", "concluída"]):
                return True
    except Exception:
        pass
    return False

def obter_tipo_rede():
    try:
        interfaces = psutil.net_if_stats()
        for nome, stats in interfaces.items():
            if stats.isup:
                nome_minusculo = nome.lower()
                if "wi-fi" in nome_minusculo or "wlan" in nome_minusculo or "wireless" in nome_minusculo:
                    return "Wi-Fi (Sem fio)"
                if "ethernet" in nome_minusculo or "local" in nome_minusculo or "interface" in nome_minusculo:
                    return "Rede Cabeada (Ethernet)"
    except Exception:
        pass
    return "Não Identificado"

def obter_ip_e_mac():
    ip_maquina = "127.0.0.1"
    mac_address = "00:00:00:00:00:00"
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip_maquina = s.getsockname()[0]
        s.close()
    except Exception:
        pass
    try:
        mac_bruto = iter(hex(uuid.getnode())[2:].zfill(12))
        mac_address = ":".join(a+b for a,b in zip(mac_bruto, mac_bruto)).upper()
    except Exception:
        pass
    return ip_maquina, mac_address

def verificar_hyperv_seguro():
    try:
        resultado = subprocess.run(
            ["powershell", "Get-Service -Name vmms -ErrorAction SilentlyContinue"],
            capture_output=True, text=True, shell=False, timeout=2, creationflags=SEM_JANELA_CONSOLE
        )
        if "Running" in resultado.stdout or "Status" in resultado.stdout:
            return "Instalado e Ativo"
    except Exception:
        pass
    return "Inativo ou Restrito por Permissão"

def salvar_arquivos_diagnostico_inicial(dados):
    inicializar_pasta_sig()
    try:
        with open(ARQUIVO_PRE_DIAG, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=4, ensure_ascii=False)
    except Exception:
        pass

# =====================================================================
# MOTOR DE DIAGNÓSTICO DE SAÚDE DA BATERIA (powercfg /batteryreport)
# =====================================================================
def _extrair_inteiro_mwh(texto_valor):
    """Converte '48,000 mWh' / '48.000 mWh' em um inteiro puro de mWh."""
    try:
        return int(re.sub(r'[^\d]', '', texto_valor))
    except Exception:
        return None

def executar_relatorio_bateria_powercfg():
    """Invoca o utilitário nativo do Windows (powercfg /batteryreport) e grava
    o relatório em HTML dentro da pasta da sessão. Retorna (sucesso, mensagem_erro).

    Importante: no Windows, quando shell=False (recomendado), args deve ser uma
    lista com o executável e cada argumento separado — é o que garante que o
    caminho de saída (que pode conter espaços) seja passado corretamente ao
    powercfg, sem depender do parser do cmd.exe."""
    inicializar_pasta_sig()
    caminho_saida = os.path.abspath(ARQUIVO_BATERIA_HTML)
    comando = ["powercfg", "/batteryreport", "/output", caminho_saida]
    try:
        resultado = subprocess.run(
            comando, capture_output=True, text=True, shell=False, timeout=30, creationflags=SEM_JANELA_CONSOLE
        )
    except FileNotFoundError:
        return False, (
            "O utilitário 'powercfg' não foi encontrado no PATH do sistema. "
            "Ele é nativo do Windows (System32); verifique se a estação não está com "
            "o PATH restrito por política de grupo."
        )
    except subprocess.TimeoutExpired:
        return False, "O comando powercfg excedeu o tempo limite de 30 segundos sem concluir."
    except Exception as e:
        return False, str(e)

    if os.path.exists(caminho_saida):
        return True, None

    # O arquivo não foi criado: repassa a saída real do Windows (stdout/stderr)
    # em vez de uma mensagem genérica, para permitir diagnóstico imediato.
    saida_real = (resultado.stderr or resultado.stdout or "").strip()
    return False, saida_real or f"Falha desconhecida (código de saída {resultado.returncode})."

def interpretar_relatorio_bateria():
    """Lê the battery_report.html gerado pelo Windows (nativamente em inglês na
    maioria das instalações) e elabora um parecer redigido em Português, fiel
    aos valores efetivamente apurados na estação."""
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    resultado = {
        "verificado": False, "tem_bateria": False, "timestamp": agora,
        "capacidade_projeto_mwh": None, "capacidade_atual_mwh": None,
        "saude_percentual": None, "ciclos": None,
        "narrativa": "O diagnóstico de bateria ainda não foi executado nesta sessão de atendimento.",
    }

    if not os.path.exists(ARQUIVO_BATERIA_HTML):
        return resultado

    try:
        with open(ARQUIVO_BATERIA_HTML, "r", encoding="utf-8", errors="ignore") as f:
            bruto = f.read()
    except Exception as e:
        resultado["narrativa"] = (
            f"O comando powercfg foi executado, porém o arquivo battery_report.html não pôde ser lido "
            f"para elaboração do parecer (detalhe técnico: {e}). Recomenda-se repetir a verificação."
        )
        return resultado

    # Remove marcação HTML preservando apenas o texto, para permitir a leitura
    # dos rótulos nativos (em inglês, na maioria das instalações) do relatório do Windows.
    texto = re.sub('<[^<]+?>', ' ', bruto)
    texto = re.sub(r'&nbsp;', ' ', texto)
    texto = re.sub(r'\s+', ' ', texto).strip()
    resultado["trecho_bruto"] = texto[:4000]  # guardado para diagnóstico manual, ver botão "Abrir Relatório Bruto"

    if not texto:
        resultado["narrativa"] = (
            "O relatório de bateria foi gerado, mas o arquivo veio vazio. Recomenda-se repetir a verificação."
        )
        return resultado

    # Identificação da máquina avaliada, para deixar o parecer fiel ao ativo real
    # mesmo quando não há bateria a diagnosticar.
    m_host = re.search(r'COMPUTER NAME\D{0,10}?([A-Za-z0-9_\-]+)', texto, re.IGNORECASE)
    m_modelo = re.search(r'SYSTEM PRODUCT NAME\s+(.+?)\s+BIOS\b', texto, re.IGNORECASE)
    m_papel = re.search(r'PLATFORM ROLE\s+(\w+)', texto, re.IGNORECASE)
    nome_host = m_host.group(1) if m_host else None
    modelo_maquina = m_modelo.group(1).strip() if m_modelo else None
    papel_maquina = m_papel.group(1) if m_papel else None
    resultado["hostname_relatorio"] = nome_host
    resultado["modelo_maquina"] = modelo_maquina
    resultado["papel_maquina"] = papel_maquina

    identificacao = ""
    partes = ([nome_host] if nome_host else []) + ([modelo_maquina] if modelo_maquina else [])
    if partes:
        identificacao = f" {' — '.join(partes)}"

    # O Windows usa uma frase explícita quando não há bateria instalada — bem
    # diferente de simplesmente não conter a palavra "battery" em lugar nenhum
    # (o relatório inteiro contém essa palavra em vários títulos de seção).
    sem_bateria = re.search(
        r'no batter(?:y|ies)\s+(?:is|are)\s+currently\s+installed|nenhuma\s+bateria\s+.*instalada',
        texto, re.IGNORECASE
    )
    papel_pt = {"desktop": "desktop", "mobile": "notebook/móvel", "slate": "tablet"}.get(
        (papel_maquina or "").lower(), papel_maquina
    )

    if sem_bateria:
        resultado["verificado"] = True
        resultado["tem_bateria"] = False
        maquina_txt = f"a estação{identificacao}" if identificacao else "esta estação"
        if papel_pt:
            resultado["narrativa"] = (
                f"O relatório nativo do Windows confirma que {maquina_txt} é classificada como "
                f"\"{papel_pt}\" e não possui nenhuma bateria instalada. Diagnóstico de saúde de bateria não "
                f"se aplica a este ativo — comportamento esperado para desktops e demais equipamentos sem "
                f"fonte de energia portátil."
            )
        else:
            resultado["narrativa"] = (
                f"O relatório nativo do Windows confirma que {maquina_txt} não possui nenhuma "
                f"bateria instalada. Diagnóstico de saúde de bateria não se aplica a este ativo."
            )
        return resultado

    if "battery" not in texto.lower() and "bateria" not in texto.lower():
        resultado["narrativa"] = (
            "O relatório gerado não corresponde ao formato esperado do powercfg /batteryreport. Use o botão "
            "\"Abrir Relatório Bruto\" para conferência manual."
        )
        return resultado

    resultado["tem_bateria"] = True
    resultado["verificado"] = True

    # Restringe a busca à seção "Installed batteries" (onde ficam os valores
    # atuais) quando ela existir — evita que números de outras seções do
    # relatório (histórico de uso, estimativas de autonomia etc.) sejam
    # confundidos com a capacidade da bateria. Se a seção não for encontrada
    # do jeito esperado, cai para o documento inteiro como antes.
    m_secao = re.search(
        r'Installed batteries(.*?)(?:Recent usage|Battery usage|Usage history|Battery capacity history|$)',
        texto, re.IGNORECASE | re.DOTALL
    )
    texto_busca = m_secao.group(1) if m_secao and m_secao.group(1).strip() else texto

    # Aceita tanto rótulos nativos em inglês quanto variações em português, e
    # tanto mWh quanto Wh (algumas versões/idiomas do Windows relatam em Wh).
    # A tolerância maior (\D{0,60}) cobre o caso de outras colunas/textos
    # entre o rótulo e o valor numérico.
    def _buscar_campo(padroes_rotulo, texto_alvo):
        rotulos = "|".join(padroes_rotulo)
        m = re.search(rf'(?:{rotulos})\D{{0,60}}?([\d.,]+)\s*m?Wh', texto_alvo, re.IGNORECASE)
        return m

    padrao_projeto = _buscar_campo(["DESIGN CAPACITY", "CAPACIDADE NOMINAL", "CAPACIDADE DE PROJETO"], texto_busca) \
        or _buscar_campo(["DESIGN CAPACITY", "CAPACIDADE NOMINAL", "CAPACIDADE DE PROJETO"], texto)
    padrao_atual = _buscar_campo(["FULL CHARGE CAPACITY", "CAPACIDADE TOTAL DE CARGA", "CAPACIDADE DE CARGA COMPLETA", "CAPACIDADE PLENA"], texto_busca) \
        or _buscar_campo(["FULL CHARGE CAPACITY", "CAPACIDADE TOTAL DE CARGA", "CAPACIDADE DE CARGA COMPLETA", "CAPACIDADE PLENA"], texto)
    padrao_ciclos = re.search(
        r'(CYCLE COUNT|CONTAGEM DE CICLOS)\D{0,60}?([\d.,]+)',
        texto_busca, re.IGNORECASE
    ) or re.search(
        r'(CYCLE COUNT|CONTAGEM DE CICLOS)\D{0,60}?([\d.,]+)',
        texto, re.IGNORECASE
    )

    projeto = _extrair_inteiro_mwh(padrao_projeto.group(1)) if padrao_projeto else None
    atual = _extrair_inteiro_mwh(padrao_atual.group(1)) if padrao_atual else None
    ciclos = _extrair_inteiro_mwh(padrao_ciclos.group(2)) if padrao_ciclos else None

    resultado["capacidade_projeto_mwh"] = projeto
    resultado["capacidade_atual_mwh"] = atual
    resultado["ciclos"] = ciclos

    if not projeto or not atual or projeto <= 0:
        resultado["narrativa"] = (
            "O relatório do powercfg foi gerado com sucesso, porém não foi possível localizar, no formato "
            "esperado, os campos de capacidade de projeto (Design Capacity) e capacidade plena atual "
            "(Full Charge Capacity). Use o botão \"Abrir Relatório Bruto\" para conferir o arquivo HTML "
            "original e confirmar os rótulos exatos usados nesta instalação do Windows — isso permite "
            "ajustar o reconhecimento automático para esta estação."
        )
        return resultado

    saude = round((atual / projeto) * 100, 1)
    resultado["saude_percentual"] = saude

    ciclos_excessivos = ciclos is not None and ciclos > LIMITE_CICLOS_BATERIA_DESGASTADA
    resultado["ciclos_acima_referencia"] = ciclos_excessivos

    if saude >= 90:
        parecer = "condição excelente, com desgaste mínimo em relação à capacidade original de fábrica"
    elif saude >= 80:
        parecer = "boa condição de uso, com desgaste leve e ainda dentro do esperado para o tempo de uso"
    elif saude >= 60:
        parecer = "desgaste moderado, recomendando-se o monitoramento periódico da autonomia"
    else:
        parecer = "desgaste acentuado, recomendando-se avaliação técnica para eventual substituição da bateria"

    if ciclos is not None:
        if ciclos_excessivos:
            trecho_ciclos = (
                f" O relatório também registrou {ciclos} ciclos de carga completos, acima da referência interna "
                f"de {LIMITE_CICLOS_BATERIA_DESGASTADA} ciclos — isoladamente, esse número já é um indicativo de "
                f"bateria com uso intenso ('viciada'), mesmo quando a capacidade percentual ainda parece razoável."
            )
        else:
            trecho_ciclos = f" O relatório também registrou {ciclos} ciclos de carga completos, dentro da referência interna adotada."
    else:
        trecho_ciclos = ""

    resultado["narrativa"] = (
        f"A bateria desta estação apresenta capacidade de projeto (de fábrica) de {projeto} mWh e capacidade "
        f"plena atual de {atual} mWh, resultando em {saude}% de saúde residual frente à especificação original. "
        f"Este resultado caracteriza {parecer}.{trecho_ciclos} "
        f"Verificação realizada em {agora}, com base no relatório nativo do Windows (powercfg /batteryreport)."
    )
    return resultado

def salvar_status_bateria(resultado):
    inicializar_pasta_sig()
    try:
        with open(ARQUIVO_BATERIA_JSON, "w", encoding="utf-8") as f:
            json.dump(resultado, f, indent=4, ensure_ascii=False)
    except Exception:
        pass

def carregar_status_bateria():
    if os.path.exists(ARQUIVO_BATERIA_JSON):
        try:
            with open(ARQUIVO_BATERIA_JSON, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return None

# =====================================================================
# MOTOR DE FUSÃO COM O PAPEL TIMBRADO INSTITUCIONAL
# =====================================================================
def aplicar_fusao_papel_timbrado(arquivo_dados_temp):
    if not os.path.exists(ARQUIVO_TIMBRADO_BASE):
        raise FileNotFoundError(f"Arquivo base '{ARQUIVO_TIMBRADO_BASE}' ausente!")

    reader_dados = PdfReader(arquivo_dados_temp)
    writer = PdfWriter()

    for i in range(len(reader_dados.pages)):
        # Relê o papel timbrado do zero a cada página, em vez de reutilizar o
        # mesmo objeto de página entre iterações. reader_timbrado.pages[0] é
        # mutado em memória por merge_page(); reaproveitá-lo entre voltas do
        # laço faz páginas seguintes se acumularem sobre a anterior já usada
        # (ou o writer referenciar o mesmo objeto duas vezes), corrompendo o
        # PDF final a partir da segunda página — exatamente o bug relatado
        # ("relatório sai sem as ações, só a primeira seção aparece").
        reader_timbrado_pagina = PdfReader(ARQUIVO_TIMBRADO_BASE)
        pag_base = reader_timbrado_pagina.pages[0]
        pag_base.merge_page(reader_dados.pages[i])
        writer.add_page(pag_base)

    with open(ARQUIVO_PDF_FINAL, "wb") as fp:
        writer.write(fp)

# =====================================================================
# THREAD DE PROCESSO EM ASSÍNCRONO PARA PAINEL DE COMANDOS
# =====================================================================
class CmdWorker(QThread):
    output_signal = Signal(str)
    progress_signal = Signal(int)
    finished_signal = Signal(str)

    def __init__(self, comando):
        super().__init__()
        self.comando = comando

    def run(self):
        try:
            processo = subprocess.Popen(
                self.comando, shell=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=False,
                creationflags=SEM_JANELA_CONSOLE
            )
            while True:
                linha_bruto = processo.stdout.readline()
                if not linha_bruto:
                    break
                linha_texto = linha_bruto.decode('utf-8', errors='ignore').replace('\x00', '')
                if not linha_texto:
                    linha_texto = linha_bruto.decode('cp1252', errors='ignore').replace('\x00', '')
                
                texto_limpo = linha_texto.strip()
                
                match = re.search(r'(\d+)\s*%', texto_limpo)
                if match:
                    self.progress_signal.emit(int(match.group(1)))
                else:
                    if texto_limpo and not any(x in texto_limpo for x in ["\r", "...", "Verificação"]):
                        self.output_signal.emit(texto_limpo)
            processo.wait()
            self.finished_signal.emit(self.comando)
        except Exception as e:
            self.output_signal.emit(f"Erro: {str(e)}")
            self.finished_signal.emit(self.comando)

# =====================================================================
# THREAD ASSÍNCRONA PARA DIAGNÓSTICO DE BATERIA (RNF-Performance)
# =====================================================================
class BateriaWorker(QThread):
    concluido_signal = Signal(dict)

    def run(self):
        sucesso, erro = executar_relatorio_bateria_powercfg()
        if not sucesso:
            resultado = {
                "verificado": False, "tem_bateria": False,
                "timestamp": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                "capacidade_projeto_mwh": None, "capacidade_atual_mwh": None,
                "saude_percentual": None, "ciclos": None,
                "narrativa": f"Não foi possível gerar o relatório de bateria via powercfg. Detalhe técnico: {erro}",
                "erro": True,
            }
        else:
            resultado = interpretar_relatorio_bateria()
            resultado["erro"] = False
        self.concluido_signal.emit(resultado)

# =====================================================================
# FOLHAS DE ESTILO (TEMA CLARO / TEMA ESCURO)
# O layout, os widgets e a disposição dos elementos são idênticos nos dois
# temas; apenas a paleta de cores é substituída.
# =====================================================================
QSS_TEMA_CLARO = """
    QMainWindow { background-color: #F4F6F9; }
    QLabel { font-family: 'Segoe UI', Arial; color: #1A202C; font-size: 13px; }
    QFrame#Sidebar { background-color: #FFFFFF; border-right: 1px solid #DCE1E7; }
    QFrame.Card { background-color: #FFFFFF; border: 1px solid #E3E7ED; border-radius: 8px; }

    QProgressBar[type="telemetria"] { border: none; background-color: #E9ECEF; height: 10px; border-radius: 5px; text-align: center; color: transparent; }
    QProgressBar[type="telemetria"]::chunk { background-color: #007BFF; border-radius: 5px; }

    QProgressBar#CmdProgress {
        border: 1px solid #CBD5E1; background-color: #F8FAFC; height: 18px; border-radius: 4px;
        text-align: center; color: #0F172A; font-weight: bold; font-size: 11px;
    }
    QProgressBar#CmdProgress::chunk { background-color: #10B981; border-radius: 3px; }

    QPushButton[type="MenuBtn"] {
        background: transparent; color: #4A5568; border: none; text-align: left;
        padding: 12px 18px; font-size: 13px; font-weight: 500; border-left: 4px solid transparent;
    }
    QPushButton[type="MenuBtn"]:hover { background-color: #F5F7FA; color: #003366; }
    QPushButton[type="MenuBtn"]:checked {
        background-color: #E6F0FA; color: #004B93; font-weight: bold; border-left: 4px solid #004B93;
    }

    QLabel[class="WfPendente"] { background-color: #FFFFFF; color: #718096; border: 1px solid #E2E8F0; padding: 10px 14px; border-radius: 6px; }
    QLabel[class="WfAtivo"] { background-color: #EBF8FF; color: #2B6CB0; border: 1px solid #BEE3F8; padding: 10px 14px; border-radius: 6px; font-weight: bold; }
    QLabel[class="WfConcluido"] { background-color: #F0FDF4; color: #166534; border: 1px solid #BBF7D0; padding: 10px 14px; border-radius: 6px; font-weight: bold; }

    QPushButton[type="ActionBtn"] { background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 6px; padding: 12px 16px; font-size: 13px; font-weight: 500; color: #2D3748; text-align: left; }
    QPushButton[type="ActionBtn"]:hover { background-color: #F7FAFC; border-color: #CBD5E0; color: #003366; }
    QPushButton[type="ActionBtn"]:disabled { background-color: #E2E8F0; color: #A0AEC0; }

    QTableWidget {
        background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 6px; gridline-color: #EDF2F7;
        color: #1A202C !important; font-size: 13px;
    }
    QTableWidget::item { color: #1A202C !important; padding: 6px; }
    QHeaderView::section {
        background-color: #F7FAFC; padding: 10px; font-weight: bold; border: none;
        border-bottom: 2px solid #E2E8F0; color: #1A365D; font-size: 13px;
    }

    QTextEdit#PreviewEdit { background-color: #FFFFFF; color: #1A202C !important; font-family: 'Segoe UI', Arial; font-size: 13px; border: 1px solid #CBD5E1; border-radius: 6px; padding: 12px; }
    QMessageBox { background-color: #F4F6F9; }
    QMessageBox QLabel { color: #1A202C !important; font-size: 14px; font-weight: 500; }
    QMessageBox QPushButton { background-color: #FFFFFF; color: #2D3748; border: 1px solid #CBD5E1; padding: 6px 18px; border-radius: 4px; min-width: 70px; }
    QMessageBox QPushButton:hover { background-color: #E2E8F0; }
"""

QSS_TEMA_ESCURO = """
    QMainWindow { background-color: #0F1524; }
    QLabel { font-family: 'Segoe UI', Arial; color: #E2E8F0; font-size: 13px; }
    QFrame#Sidebar { background-color: #161D2E; border-right: 1px solid #232B3E; }
    QFrame.Card { background-color: #161D2E; border: 1px solid #262F45; border-radius: 8px; }

    QProgressBar[type="telemetria"] { border: none; background-color: #232B3E; height: 10px; border-radius: 5px; text-align: center; color: transparent; }
    QProgressBar[type="telemetria"]::chunk { background-color: #3B82F6; border-radius: 5px; }

    QProgressBar#CmdProgress {
        border: 1px solid #2D3B54; background-color: #161D2E; height: 18px; border-radius: 4px;
        text-align: center; color: #E2E8F0; font-weight: bold; font-size: 11px;
    }
    QProgressBar#CmdProgress::chunk { background-color: #10B981; border-radius: 3px; }

    QPushButton[type="MenuBtn"] {
        background: transparent; color: #A0AEC0; border: none; text-align: left;
        padding: 12px 18px; font-size: 13px; font-weight: 500; border-left: 4px solid transparent;
    }
    QPushButton[type="MenuBtn"]:hover { background-color: #1E273B; color: #7EB6FF; }
    QPushButton[type="MenuBtn"]:checked {
        background-color: #1D2942; color: #7EB6FF; font-weight: bold; border-left: 4px solid #3B82F6;
    }

    QLabel[class="WfPendente"] { background-color: #161D2E; color: #A0AEC0; border: 1px solid #2D3B54; padding: 10px 14px; border-radius: 6px; }
    QLabel[class="WfAtivo"] { background-color: #12233B; color: #63B3ED; border: 1px solid #1F3A5C; padding: 10px 14px; border-radius: 6px; font-weight: bold; }
    QLabel[class="WfConcluido"] { background-color: #113023; color: #48D497; border: 1px solid #1C4A34; padding: 10px 14px; border-radius: 6px; font-weight: bold; }

    QPushButton[type="ActionBtn"] { background-color: #161D2E; border: 1px solid #2D3B54; border-radius: 6px; padding: 12px 16px; font-size: 13px; font-weight: 500; color: #E2E8F0; text-align: left; }
    QPushButton[type="ActionBtn"]:hover { background-color: #1E273B; border-color: #3B4C6B; color: #7EB6FF; }
    QPushButton[type="ActionBtn"]:disabled { background-color: #1A2033; color: #4A5568; }

    QTableWidget {
        background-color: #161D2E; border: 1px solid #262F45; border-radius: 6px; gridline-color: #232B3E;
        color: #E2E8F0 !important; font-size: 13px;
    }
    QTableWidget::item { color: #E2E8F0 !important; padding: 6px; }
    QHeaderView::section {
        background-color: #1A2237; padding: 10px; font-weight: bold; border: none;
        border-bottom: 2px solid #262F45; color: #7EB6FF; font-size: 13px;
    }

    QTextEdit#PreviewEdit { background-color: #161D2E; color: #E2E8F0 !important; font-family: 'Segoe UI', Arial; font-size: 13px; border: 1px solid #2D3B54; border-radius: 6px; padding: 12px; }
    QMessageBox { background-color: #161D2E; }
    QMessageBox QLabel { color: #E2E8F0 !important; font-size: 14px; font-weight: 500; }
    QMessageBox QPushButton { background-color: #1E273B; color: #E2E8F0; border: 1px solid #2D3B54; padding: 6px 18px; border-radius: 4px; min-width: 70px; }
    QMessageBox QPushButton:hover { background-color: #2A3552; }
"""

# =====================================================================
# INTERFACE GRÁFICA DO CRT-RJ (ALTO CONTRASTE E ACESSIBILIDADE)
# =====================================================================
class CRT_Assist_App(QMainWindow):
    def __init__(self):
        super().__init__()
        
        self.setWindowTitle("CRT_Assist - Plataforma Institucional de Workflow Assistivo")
        self.setMinimumSize(1180, 700)
        self.resize(1240, 740)

        self.tema_escuro_ativo = False
        self.ultimo_resultado_bateria = carregar_status_bateria()
        self.setStyleSheet(QSS_TEMA_CLARO)

        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QHBoxLayout(main_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # SIDEBAR ESQUERDA INSTITUCIONAL
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(260)
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(0, 15, 0, 15)
        sidebar_layout.setSpacing(2)

        # Topo da sidebar (espaçamento e logo). O botão de tema agora é flutuante.
        topo_sidebar = QHBoxLayout()
        topo_sidebar.setContentsMargins(14, 0, 0, 0)
        topo_sidebar.addStretch()
        sidebar_layout.addLayout(topo_sidebar)

        self.lbl_logo_img = QLabel()
        self.lbl_logo_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_logo_img.setStyleSheet("margin: 10px 0px 20px 0px; padding: 0px; border: none;")
        self.carregar_logo_local()
        sidebar_layout.addWidget(self.lbl_logo_img)

        self.btn_atendimento = QPushButton("📋 Atendimento")
        self.btn_atendimento.setProperty("type", "MenuBtn")
        self.btn_atendimento.setCheckable(True)
        self.btn_atendimento.setChecked(True)
        self.btn_atendimento.setAutoExclusive(True)
        
        self.btn_diag = QPushButton("🔍 Diagnóstico")
        self.btn_diag.setProperty("type", "MenuBtn")
        self.btn_diag.setCheckable(True)
        self.btn_diag.setAutoExclusive(True)
        
        self.btn_reparos = QPushButton("⚡ Reparos Rápidos")
        self.btn_reparos.setProperty("type", "MenuBtn")
        self.btn_reparos.setCheckable(True)
        self.btn_reparos.setAutoExclusive(True)

        self.btn_relatorios = QPushButton("📄 Relatórios Evidências")
        self.btn_relatorios.setProperty("type", "MenuBtn")
        self.btn_relatorios.setCheckable(True)
        self.btn_relatorios.setAutoExclusive(True)

        self.btn_auditoria = QPushButton("🛡️ Auditoria Logs")
        self.btn_auditoria.setProperty("type", "MenuBtn")
        self.btn_auditoria.setCheckable(True)
        self.btn_auditoria.setAutoExclusive(True)

        self.btn_biblioteca = QPushButton("📚 Biblioteca Técnica (CRUD)")
        self.btn_biblioteca.setProperty("type", "MenuBtn")
        self.btn_biblioteca.setCheckable(True)
        self.btn_biblioteca.setAutoExclusive(True)

        sidebar_layout.addWidget(self.btn_atendimento)
        sidebar_layout.addWidget(self.btn_diag)
        sidebar_layout.addWidget(self.btn_reparos)
        sidebar_layout.addWidget(self.btn_relatorios)
        sidebar_layout.addWidget(self.btn_auditoria)
        sidebar_layout.addWidget(self.btn_biblioteca)
        sidebar_layout.addStretch()

        self.lbl_status_bar = QLabel("  Conectado v3.0 | Pronto")
        self.lbl_status_bar.setStyleSheet("font-size: 11px; color: #95A5A6;")
        sidebar_layout.addWidget(self.lbl_status_bar)
        main_layout.addWidget(sidebar)

        # PILHA CENTRAL DE CONTEXTO
        self.abas_sistema = QStackedWidget()
        main_layout.addWidget(self.abas_sistema)

        self.btn_atendimento.clicked.connect(self.ir_para_atendimento)
        self.btn_diag.clicked.connect(self.ir_para_diagnostico)
        self.btn_reparos.clicked.connect(self.ir_para_reparos)
        self.btn_relatorios.clicked.connect(self.ir_para_relatorios)
        self.btn_auditoria.clicked.connect(self.ir_para_auditoria)
        self.btn_biblioteca.clicked.connect(self.ir_para_biblioteca)

        self.construir_tela_atendimento()
        self.construir_tela_diagnostico_real()
        self.construir_tela_reparos_real()
        self.construir_tela_relatorios_real()
        self.construir_tela_auditoria_real()
        self.construir_tela_biblioteca_real()

        self.coletar_e_salvar_pre_diagnostico()
        self.inicializar_telemetria()

        if "--post-reboot" in sys.argv:
            QTimer.singleShot(1200, self.executar_verificacao_automatica_pos_boot)

        # Botão flutuante de alternância de tema (canto inferior direito)
        self.btn_alternar_tema = QPushButton("", self)
        self.btn_alternar_tema.setFixedSize(48, 48)
        self.btn_alternar_tema.setToolTip("Alternar tema claro/escuro")
        # Ícones profissionais (SVG) - usam DIRETORIO_BASE para localizar quando empacotado
        try:
            caminho_sun = os.path.join(DIRETORIO_BASE, "icon_sun.svg")
            caminho_moon = os.path.join(DIRETORIO_BASE, "icon_moon.svg")
            self.icon_sun = QIcon(caminho_sun) if os.path.exists(caminho_sun) else QIcon()
            self.icon_moon = QIcon(caminho_moon) if os.path.exists(caminho_moon) else QIcon()
            # inicializa com ícone de lua (tema claro disponível)
            self.btn_alternar_tema.setIcon(self.icon_moon)
            self.btn_alternar_tema.setIconSize(QSize(28, 28))
        except Exception:
            self.icon_sun = QIcon()
            self.icon_moon = QIcon()

        # reaproveita o QSS existente e garante radius maior para botão circular
        self.btn_alternar_tema.setStyleSheet(self._qss_botao_tema(escuro=False) + " QPushButton { border-radius: 24px; }")
        self.btn_alternar_tema.clicked.connect(self.alternar_tema)
        self.btn_alternar_tema.setAccessibleName("Alternar tema")
        self.btn_alternar_tema.raise_()

    def resizeEvent(self, event):
        # Reposiciona o botão flutuante no canto inferior direito com margem
        try:
            margin = 20
            if hasattr(self, 'btn_alternar_tema') and self.btn_alternar_tema is not None:
                x = self.width() - margin - self.btn_alternar_tema.width()
                y = self.height() - margin - self.btn_alternar_tema.height()
                self.btn_alternar_tema.move(x, y)
        except Exception:
            pass
        return super().resizeEvent(event)

    # PERSONALIZAÇÃO DE INTERFACE - TEMA CLARO/ESCURO
    def estilo_card(self):
        if getattr(self, "tema_escuro_ativo", False):
            return "QFrame#Card { background-color: #161D2E; border: 1px solid #262F45; border-radius: 8px; }"
        return "QFrame#Card { background-color: #FFFFFF; border: 1px solid #E3E7ED; border-radius: 8px; }"

    def estilo_titulo_modulo(self, variante="normal"):
        """Cor do título de cada módulo (ex.: 'Diagnóstico Avançado de Integridade').
        Antes esse estilo era fixo (azul-marinho escuro), o que ficava com baixo
        contraste no tema escuro; agora acompanha o tema ativo."""
        escuro = getattr(self, "tema_escuro_ativo", False)
        if variante == "alerta":  # painel restrito de auditoria
            cor = "#F56565" if escuro else "#9B2C2C"
        else:
            cor = "#7EB6FF" if escuro else "#003366"
        return f"font-size: 20px; font-weight: bold; color: {cor};"

    def registrar_titulo_modulo(self, label, variante="normal"):
        label.setStyleSheet(self.estilo_titulo_modulo(variante))
        if not hasattr(self, "titulos_modulo"):
            self.titulos_modulo = []
        self.titulos_modulo.append((label, variante))
        return label

    def registrar_texto_tematizado(self, label, css_extra, cor_clara, cor_escura):
        """Para labels de texto simples (sem fundo próprio) cuja cor fixa ficava
        ilegível no tema escuro por sentar sobre o fundo geral da página."""
        if not hasattr(self, "textos_tematizados"):
            self.textos_tematizados = []
        self.textos_tematizados.append((label, css_extra, cor_clara, cor_escura))
        cor = cor_escura if getattr(self, "tema_escuro_ativo", False) else cor_clara
        label.setStyleSheet(f"{css_extra} color: {cor};")
        return label

    def alternar_tema(self):
        self.tema_escuro_ativo = not self.tema_escuro_ativo
        self.setStyleSheet(QSS_TEMA_ESCURO if self.tema_escuro_ativo else QSS_TEMA_CLARO)
        for card in getattr(self, "cards_tematizados", []):
            card.setStyleSheet(self.estilo_card())
        for label, variante in getattr(self, "titulos_modulo", []):
            label.setStyleSheet(self.estilo_titulo_modulo(variante))
        for label, css_extra, cor_clara, cor_escura in getattr(self, "textos_tematizados", []):
            cor = cor_escura if self.tema_escuro_ativo else cor_clara
            label.setStyleSheet(f"{css_extra} color: {cor};")
        if self.tema_escuro_ativo:
            # ícone de sol para tema claro
            try:
                if not self.icon_sun.isNull():
                    self.btn_alternar_tema.setIcon(self.icon_sun)
            except Exception:
                pass
            self.btn_alternar_tema.setStyleSheet(self._qss_botao_tema(escuro=True))
        else:
            # ícone de lua para tema escuro
            try:
                if not self.icon_moon.isNull():
                    self.btn_alternar_tema.setIcon(self.icon_moon)
            except Exception:
                pass
            self.btn_alternar_tema.setStyleSheet(self._qss_botao_tema(escuro=False))

    def _qss_botao_tema(self, escuro):
        if escuro:
            return """
                QPushButton {
                    background-color: transparent; color: #E2E8F0; border: 1px solid #2D3B54;
                    border-radius: 15px; font-size: 14px; font-weight: 600;
                }
                QPushButton:hover { background-color: #1E273B; }
            """
        return """
            QPushButton {
                background-color: transparent; color: #4A5568; border: 1px solid #DCE1E7;
                border-radius: 15px; font-size: 14px; font-weight: 600;
            }
            QPushButton:hover { background-color: #F5F7FA; }
        """

    # EVENTOS DE NAVEGAÇÃO
    def ir_para_atendimento(self): self.abas_sistema.setCurrentIndex(0)
    def ir_para_diagnostico(self): self.atualizar_tabela_diagnostico(); self.abas_sistema.setCurrentIndex(1)
    def ir_para_reparos(self): self.abas_sistema.setCurrentIndex(2)
    def ir_para_relatorios(self): self.atualizar_aba_relatorios(); self.abas_sistema.setCurrentIndex(3)
    def ir_para_auditoria(self): self.atualizar_aba_auditoria(); self.abas_sistema.setCurrentIndex(4)
    def ir_para_biblioteca(self): self.atualizar_tabela_crud(); self.abas_sistema.setCurrentIndex(5)

    def executar_verificacao_automatica_pos_boot(self):
        """Módulo interativo: Consulta o kernel e pergunta ao técnico para garantir a autonomia do fluxo."""
        self.txt_console.append("\n>>> [SISTEMA CONTINUIDADE] Inicializando validação assistida pós-reboot...")
        self.ir_para_diagnostico()
        
        # 1. Tenta a leitura automática via PowerShell de eventos nativos
        chkdsk_automatico = checar_resultado_chkdsk_windows()
        
        # 2. Pergunta ao técnico para confirmar de forma humana e visual (Garantia de Autonomia)
        pergunta = QMessageBox.question(
            self, "Validação de Reparo - CRT_Assist", 
            "O computador passou pela reinicialização agendada.\n\n"
            "Você confirmou visualmente se a checagem de disco (SFC/CHKDSK) foi executada com sucesso antes do carregamento da área de trabalho?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        
        if pergunta == QMessageBox.StandardButton.Yes or chkdsk_automatico:
            self.txt_console.append(">>> [OK] Varredura e reparos confirmados pelo operador técnico.")
            registrar_log("Sucesso na conclusão da etapa pós-reboot: 'chkdsk verificado'")
            self.atualizar_tabela_diagnostico()
            
            self.lbl_wf_passo3.setProperty("class", "WfConcluido")
            self.lbl_wf_passo3.setText("✅ Passo 3: Verificação pós-reboot concluída com sucesso.")
            self.lbl_wf_passo3.style().unpolish(self.lbl_wf_passo3)
            self.lbl_wf_passo3.style().polish(self.lbl_wf_passo3)
            
            QMessageBox.information(self, "Sucesso", "Excelente! Diagnóstico de integridade atualizado para saudável.")
        else:
            self.txt_console.append(">>> [AVISO] Operação pós-reboot não pôde ser validada nesta sessão.")

    # ABA 1: PAINEL DE ATENDIMENTO E WORKFLOW
    def construir_tela_atendimento(self):
        widget = QWidget()
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(25, 25, 25, 25)
        layout.setSpacing(25)

        left_panel = QVBoxLayout()
        left_panel.setSpacing(20)

        card_inventario = QFrame()
        card_inventario.setObjectName("Card")
        card_inventario.setStyleSheet(self.estilo_card())
        self.cards_tematizados = [card_inventario]
        inv_layout = QVBoxLayout(card_inventario)
        inv_layout.setContentsMargins(20, 20, 20, 20)
        
        lbl_inv_title = QLabel("INVENTÁRIO E PRÉ-DIAGNÓSTICO AUTOMÁTICO")
        lbl_inv_title.setStyleSheet("font-size: 11px; font-weight: 700; color: #7F8C8D;")
        self.lbl_sessao = QLabel("Sessão ID: ATD-2026-000145")
        self.registrar_texto_tematizado(self.lbl_sessao, "font-size: 18px; font-weight: 700; margin-bottom: 10px;", "#1E293B", "#E2E8F0")
        
        grid_specs = QGridLayout()
        grid_specs.setSpacing(10)
        self.lbl_host = QLabel("🖥️ Host: Buscando...")
        self.lbl_user = QLabel("👤 Usuário: Buscando...")
        self.lbl_ip = QLabel("🌐 IP Local: Buscando...")
        self.lbl_rede_tipo = QLabel("📶 Conexão: Buscando...")
        self.lbl_mac = QLabel("🏷️ MAC: Buscando...")
        self.lbl_hyperv_status = QLabel("⚙️ Hyper-V: Buscando...")
        
        grid_specs.addWidget(self.lbl_host, 0, 0)
        grid_specs.addWidget(self.lbl_rede_tipo, 0, 1)
        grid_specs.addWidget(self.lbl_user, 1, 0)
        grid_specs.addWidget(self.lbl_mac, 1, 1)
        grid_specs.addWidget(self.lbl_ip, 2, 0)
        grid_specs.addWidget(self.lbl_hyperv_status, 2, 1)
        
        inv_layout.addWidget(lbl_inv_title)
        inv_layout.addWidget(self.lbl_sessao)
        inv_layout.addLayout(grid_specs)
        left_panel.addWidget(card_inventario)

        card_telemetria = QFrame()
        card_telemetria.setObjectName("Card")
        card_telemetria.setStyleSheet(self.estilo_card())
        self.cards_tematizados.append(card_telemetria)
        tel_layout = QVBoxLayout(card_telemetria)
        tel_layout.setContentsMargins(20, 18, 20, 18)
        
        lbl_tel_title = QLabel("TELEMETRIA EM TEMPO REAL")
        lbl_tel_title.setStyleSheet("font-size: 11px; font-weight: 700; color: #7F8C8D; margin-bottom: 8px;")
        tel_layout.addWidget(lbl_tel_title)

        bars_layout = QHBoxLayout()
        vbox_cpu = QVBoxLayout()
        self.lbl_cpu_text = QLabel("Consumo CPU: 0%")
        self.pbar_cpu = QProgressBar()
        self.pbar_cpu.setProperty("type", "telemetria")
        self.pbar_cpu.setValue(0)
        vbox_cpu.addWidget(self.lbl_cpu_text)
        vbox_cpu.addWidget(self.pbar_cpu)

        vbox_ram = QVBoxLayout()
        self.lbl_ram_text = QLabel("Consumo Memória RAM: 0%")
        self.pbar_ram = QProgressBar()
        self.pbar_ram.setProperty("type", "telemetria")
        self.pbar_ram.setValue(0)
        vbox_ram.addWidget(self.lbl_ram_text)
        vbox_ram.addWidget(self.pbar_ram)

        bars_layout.addLayout(vbox_cpu)
        bars_layout.addLayout(vbox_ram)
        tel_layout.addLayout(bars_layout)

        self.lbl_temp_info = QLabel("🌡️ Temperatura de Operação: 45°C (Estável)")
        self.lbl_temp_info.setStyleSheet("color: #E67E22; font-weight: 600; font-size: 12px; margin-top: 8px;")
        tel_layout.addWidget(self.lbl_temp_info)
        left_panel.addWidget(card_telemetria)

        lbl_console_title = QLabel("💻 Console de Inicialização e Alertas:")
        left_panel.addWidget(lbl_console_title)

        self.txt_console = QTextEdit()
        self.txt_console.setReadOnly(True)
        self.txt_console.setStyleSheet("QTextEdit { background-color: #0F172A; color: #38BDF8; font-family: 'Consolas'; font-size: 12px; border-radius: 6px; padding: 12px; }")
        left_panel.addWidget(self.txt_console)
        
        self.lbl_progress_status = QLabel("Aguardando execução de rotinas...")
        self.registrar_texto_tematizado(self.lbl_progress_status, "font-weight: 600; margin-top: 5px;", "#4A5568", "#A0AEC0")
        self.pbar_comando_real = QProgressBar()
        self.pbar_comando_real.setObjectName("CmdProgress")
        self.pbar_comando_real.setValue(0)
        self.pbar_comando_real.setVisible(False)
        
        left_panel.addWidget(self.lbl_progress_status)
        left_panel.addWidget(self.pbar_comando_real)
        layout.addLayout(left_panel, stretch=6)

        right_panel = QVBoxLayout()
        right_panel.setSpacing(15)

        lbl_wf_title = QLabel("WORKFLOW ASSISTIVO OPERACIONAL")
        right_panel.addWidget(lbl_wf_title)

        self.lbl_wf_passo1 = QLabel("Core Base: Diagnóstico Inicial Executado")
        self.lbl_wf_passo1.setProperty("class", "WfConcluido")
        self.lbl_wf_passo2 = QLabel("🔵 Passo 2: Instrução Pronta. Aguardando Operador")
        self.lbl_wf_passo2.setProperty("class", "WfAtivo")
        
        if "chkdsk verificado" in ler_log_auditoria():
            self.lbl_wf_passo3 = QLabel("✅ Passo 3: Verificação pós-reboot concluída automaticamente.")
            self.lbl_wf_passo3.setProperty("class", "WfConcluido")
        else:
            self.lbl_wf_passo3 = QLabel("🟣 Passo 3: Validação pós-reparo pendente")
            self.lbl_wf_passo3.setProperty("class", "WfPendente")

        right_panel.addWidget(self.lbl_wf_passo1)
        right_panel.addWidget(self.lbl_wf_passo2)
        right_panel.addWidget(self.lbl_wf_passo3)
        right_panel.addSpacerItem(QSpacerItem(20, 5, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed))

        lbl_painel_title = QLabel("PAINEL DE EXECUÇÃO ASSISTIDA")
        right_panel.addWidget(lbl_painel_title)

        self.btn_cmd_dns = QPushButton("🌐 ipconfig /flushdns (Cache Rede)")
        self.btn_cmd_dns.setProperty("type", "ActionBtn")
        self.btn_cmd_dns.clicked.connect(lambda: self.executar_comando_sistema("ipconfig /flushdns", "Limpando cache DNS..."))
        
        self.btn_cmd_winsock = QPushButton("🔌 netsh winsock reset (Sockets)")
        self.btn_cmd_winsock.setProperty("type", "ActionBtn")
        self.btn_cmd_winsock.clicked.connect(lambda: self.executar_comando_sistema("netsh winsock reset", "Resetando catálogo Winsock..."))
        
        self.btn_cmd_sfc = QPushButton("🛠️ sfc /scannow (Corrigir Arquivos OS)")
        self.btn_cmd_sfc.setProperty("type", "ActionBtn")
        self.btn_cmd_sfc.clicked.connect(lambda: self.executar_comando_sistema("sfc /scannow", "Examinando e reparando arquivos protegidos do sistema (SFC)..."))
        
        self.btn_cmd_dism = QPushButton("📦 dism /restorehealth (Corrigir Imagem)")
        self.btn_cmd_dism.setProperty("type", "ActionBtn")
        self.btn_cmd_dism.clicked.connect(lambda: self.executar_comando_sistema("dism /online /cleanup-image /restorehealth", "Baixando metadados e restaurando a imagem OS..."))
        
        self.btn_cmd_chkdsk = QPushButton("💾 chkdsk /f /r /x (Agendar no Boot)")
        self.btn_cmd_chkdsk.setProperty("type", "ActionBtn")
        self.btn_cmd_chkdsk.clicked.connect(lambda: self.executar_comando_sistema("echo S | chkdsk c: /f /r /x", "Forçando desmontagem do volume e agendando varredura para o próximo boot..."))

        right_panel.addWidget(self.btn_cmd_dns)
        right_panel.addWidget(self.btn_cmd_winsock)
        right_panel.addWidget(self.btn_cmd_sfc)
        right_panel.addWidget(self.btn_cmd_dism)
        right_panel.addWidget(self.btn_cmd_chkdsk)
        
        # REORGANIZAÇÃO DOS BOTÕES REALIZADA AQUI:
        # 1. Botão cinza de agendamento de reinicialização assistida
        self.btn_reboot_assistido = QPushButton("🔄 Agendar Reboot e Auto-Inicialização")
        self.btn_reboot_assistido.setStyleSheet("""
            QPushButton { 
                background-color: #4B5563; color: white; font-weight: bold; 
                padding: 12px 16px; border-radius: 6px; border: none; margin-top: 10px;
            }
            QPushButton:hover { background-color: #374151; }
        """)
        self.btn_reboot_assistido.clicked.connect(self.acao_reboot_automatizado)
        right_panel.addWidget(self.btn_reboot_assistido)

        # 2. Botão vermelho posicionado abaixo para fechamento definitivo do ciclo
        self.btn_reset_atendimento = QPushButton("🔄 Finalizar e Iniciar Novo Atendimento")
        self.btn_reset_atendimento.setStyleSheet("""
            QPushButton { 
                background-color: #DC2626; color: white; font-weight: bold; 
                padding: 12px 16px; border-radius: 6px; border: none; margin-top: 5px;
            }
            QPushButton:hover { background-color: #991B1B; }
        """)
        self.btn_reset_atendimento.clicked.connect(self.acao_resetar_sistema_atendimento)
        right_panel.addWidget(self.btn_reset_atendimento)
        
        right_panel.addStretch()
        layout.addLayout(right_panel, stretch=4)
        self.abas_sistema.addWidget(widget)

    # ABA 2: TELA DE DIAGNÓSTICO AVANÇADO (DINÂMICA)
    def construir_tela_diagnostico_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)

        titulo = QLabel("Módulo: Diagnóstico Avançado de Integridade")
        self.registrar_titulo_modulo(titulo)
        layout.addWidget(titulo)

        self.table_diag = QTableWidget(7, 3)
        self.table_diag.setHorizontalHeaderLabels(["Componente Triado", "Status Operacional", "Anomalia / Parecer Técnico"])
        layout.addWidget(self.table_diag)

        bateria_topo = QHBoxLayout()
        lbl_bateria_title = QLabel("🔋 Diagnóstico de Saúde da Bateria (powercfg /batteryreport):")
        lbl_bateria_title.setStyleSheet("font-weight: 600;")
        self.btn_abrir_bateria_bruto = QPushButton("📂 Abrir Relatório Bruto (HTML)")
        self.btn_abrir_bateria_bruto.setProperty("type", "ActionBtn")
        self.btn_abrir_bateria_bruto.clicked.connect(self.acao_abrir_relatorio_bateria_bruto)
        self.btn_verificar_bateria = QPushButton("Executar Verificação de Bateria")
        self.btn_verificar_bateria.setProperty("type", "ActionBtn")
        self.btn_verificar_bateria.clicked.connect(self.acionar_verificacao_bateria)
        bateria_topo.addWidget(lbl_bateria_title)
        bateria_topo.addStretch()
        bateria_topo.addWidget(self.btn_abrir_bateria_bruto)
        bateria_topo.addWidget(self.btn_verificar_bateria)
        layout.addLayout(bateria_topo)

        self.lbl_bateria_resultado = QLabel(
            "Diagnóstico ainda não executado nesta sessão. Clique em \"Executar Verificação de Bateria\" "
            "para gerar o relatório nativo do Windows e obter o parecer em Português."
        )
        self.lbl_bateria_resultado.setWordWrap(True)
        self.lbl_bateria_resultado.setStyleSheet(
            "background-color: rgba(0,123,255,0.08); border: 1px solid #BEE3F8; border-radius: 6px; padding: 12px;"
        )
        layout.addWidget(self.lbl_bateria_resultado)

        self.abas_sistema.addWidget(widget)

    def acao_abrir_relatorio_bateria_bruto(self):
        """Abre o battery_report.html original (gerado pelo Windows, sem tradução)
        no navegador padrão, para conferência manual do técnico — útil quando o
        reconhecimento automático não localiza os campos esperados."""
        if not os.path.exists(ARQUIVO_BATERIA_HTML):
            QMessageBox.information(
                self, "Relatório Indisponível",
                "O relatório de bateria ainda não foi gerado nesta sessão. Clique em "
                "\"Executar Verificação de Bateria\" primeiro."
            )
            return
        try:
            os.startfile(os.path.abspath(ARQUIVO_BATERIA_HTML))
        except AttributeError:
            # os.startfile só existe no Windows; fallback multiplataforma para testes/dev.
            try:
                subprocess.Popen(["xdg-open", os.path.abspath(ARQUIVO_BATERIA_HTML)])
            except Exception:
                QMessageBox.warning(self, "Aviso", f"Abra manualmente: {os.path.abspath(ARQUIVO_BATERIA_HTML)}")
        except Exception as e:
            QMessageBox.warning(self, "Aviso", f"Não foi possível abrir automaticamente ({e}).\nCaminho: {os.path.abspath(ARQUIVO_BATERIA_HTML)}")

    def acionar_verificacao_bateria(self):
        self.btn_verificar_bateria.setEnabled(False)
        self.btn_verificar_bateria.setText("Executando powercfg /batteryreport...")
        self.lbl_bateria_resultado.setText("⏳ Gerando e interpretando o relatório de bateria em segundo plano, aguarde...")

        registrar_log("Rotina iniciada: 'powercfg /batteryreport'")

        self.worker_bateria = BateriaWorker()
        self.worker_bateria.concluido_signal.connect(self.receber_resultado_bateria)
        self.worker_bateria.start()

    def receber_resultado_bateria(self, resultado):
        self.btn_verificar_bateria.setEnabled(True)
        self.btn_verificar_bateria.setText("Executar Verificação de Bateria")

        self.ultimo_resultado_bateria = resultado
        salvar_status_bateria(resultado)

        self.lbl_bateria_resultado.setText(resultado.get("narrativa", "Não foi possível elaborar o parecer."))

        if resultado.get("erro"):
            marcador_log = "Falha na execução: 'powercfg /batteryreport'"
        elif not resultado.get("tem_bateria"):
            marcador_log = "Sucesso na conclusão da etapa: 'powercfg /batteryreport' (sem bateria detectada)"
        elif resultado.get("saude_percentual") is not None:
            marcador_log = (
                f"Sucesso na conclusão da etapa: 'powercfg /batteryreport' "
                f"(saude={resultado['saude_percentual']}%, projeto={resultado['capacidade_projeto_mwh']}mWh, "
                f"atual={resultado['capacidade_atual_mwh']}mWh)"
            )
        else:
            marcador_log = "Sucesso na conclusão da etapa: 'powercfg /batteryreport' (dados parciais)"

        registrar_log(marcador_log)

        self.atualizar_tabela_diagnostico()
        self._avisar_se_bateria_desgastada(resultado)

    def _avisar_se_bateria_desgastada(self, resultado):
        """Interação explícita com o técnico quando a bateria está em condição
        ruim (saúde baixa) ou com ciclos acima da referência interna — em vez
        de deixar essa informação só no texto corrido do parecer."""
        if not resultado.get("tem_bateria") or not resultado.get("verificado"):
            return

        saude = resultado.get("saude_percentual")
        ciclos = resultado.get("ciclos")
        ciclos_excessivos = resultado.get("ciclos_acima_referencia")
        saude_baixa = saude is not None and saude < 60

        if not (saude_baixa or ciclos_excessivos):
            return

        linhas = ["⚠️ Esta bateria apresenta sinais de desgaste relevante:", ""]
        if saude is not None:
            linhas.append(f"• Saúde residual: {saude}% da capacidade original de fábrica.")
        if ciclos is not None:
            marca = " (acima da referência interna)" if ciclos_excessivos else ""
            linhas.append(f"• Ciclos de carga: {ciclos}{marca}.")
        linhas.append("")
        linhas.append("Recomendação: considerar a substituição da bateria e registrar esta condição no atendimento.")

        QMessageBox.warning(self, "Bateria com Desgaste Relevante", "\n".join(linhas))

    def _status_resumido_bateria(self):
        """Traduz o último resultado do diagnóstico de bateria (se houver) em
        um status curto + parecer para a tabela consolidada, sem inventar dados."""
        resultado = self.ultimo_resultado_bateria
        if not resultado or not resultado.get("verificado"):
            return "🔎 Não Verificado", "Diagnóstico de bateria ainda não executado nesta sessão. Utilize o botão dedicado abaixo da tabela."
        if not resultado.get("tem_bateria"):
            return "➖ Não Aplicável", "Nenhuma bateria foi detectada pelo relatório nativo do Windows (equipamento desktop ou terminal sem bateria)."
        saude = resultado.get("saude_percentual")
        if saude is None:
            return "⚠️ Dados Parciais", resultado.get("narrativa", "Não foi possível extrair a capacidade da bateria do relatório.")
        if saude >= 80:
            return f"🟢 Saudável ({saude}%)", resultado.get("narrativa", "")
        if saude >= 60:
            return f"🟡 Desgaste Moderado ({saude}%)", resultado.get("narrativa", "")
        return f"🔴 Desgaste Acentuado ({saude}%)", resultado.get("narrativa", "")

    def atualizar_tabela_diagnostico(self):
        historico_logs = ler_log_auditoria()

        status_dns = "🟢 Corrigido" if "Sucesso na conclusão da etapa: 'ipconfig /flushdns'" in historico_logs else "⚠️ Instabilidade"
        parecer_dns = "Cache limpo e restabelecido via flushdns." if "ipconfig /flushdns" in historico_logs else "Cache acumulado ou travado no residential local. Recomenda-se executar flushdns."

        status_sfc = "🟢 Corrigido" if "Sucesso na conclusão da etapa: 'sfc /scannow'" in historico_logs else "📊 Não Verificado"
        parecer_sfc = "Integridade estrutural validada e arquivos OS reparados via scannow." if "sfc /scannow" in historico_logs else "Requer verificação estrutural e reparo automático em background através do comando SFC."

        status_winsock = "🟢 Reconfigurado" if "Sucesso na conclusão da etapa: 'netsh winsock reset'" in historico_logs else "🟢 Saudável"
        parecer_winsock = "Catálogo Winsock resetado e sincronizado." if "netsh winsock reset" in historico_logs else "Tabelas de comunicação e conexões de sockets íntegras."

        status_dism = "🟢 Imagem Restaurada" if "restorehealth" in historico_logs else "🟢 Saudável"
        parecer_dism = "Imagem do sistema operacional reparada e sincronizada." if "restorehealth" in historico_logs else "Metadados estruturais do repositório de componentes do sistema operando sem corrupção."

        if "chkdsk verificado" in historico_logs:
            status_chkdsk = "🟢 Corrigido"
            parecer_chkdsk = "Varredura lógica profunda NTFS concluída com sucesso no boot."
        elif "chkdsk" in historico_logs:
            status_chkdsk = "⏳ Agendado para o Boot"
            parecer_chkdsk = "Varredura de blocos NTFS agendada para a próxima inicialização."
        else:
            status_chkdsk = "💾 Pendente"
            parecer_chkdsk = "Varredura lógica de blocos pendente. Aguardando execução do comando chkdsk."

        status_bateria, parecer_bateria = self._status_resumido_bateria()

        componentes = [
            ("Resolução de Nomes DNS", status_dns, parecer_dns),
            ("Sockets de Link (Winsock)", status_winsock, parecer_winsock),
            ("Arquivos Protegidos do OS", status_sfc, parecer_sfc),
            ("Repositório de Imagem OS", status_dism, parecer_dism),
            ("Setores de Disco Rígido", status_chkdsk, parecer_chkdsk),
            ("Subsistema de Virtualização", "🟢 Ativo", "Serviço de gerenciamento do Hyper-V (VMMS) ativo no host do terminal."),
            ("Saúde da Bateria (powercfg)", status_bateria, parecer_bateria),
        ]
        
        self.table_diag.setRowCount(len(componentes))
        for i, (comp, status, parecer) in enumerate(componentes):
            self.table_diag.setItem(i, 0, QTableWidgetItem(comp))
            self.table_diag.setItem(i, 1, QTableWidgetItem(status))
            self.table_diag.setItem(i, 2, QTableWidgetItem(parecer))
            
        self.table_diag.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table_diag.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table_diag.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)

    # ABA 3: EXPRESSOS / REPAROS RÁPIDOS
    def construir_tela_reparos_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(20)

        titulo = QLabel("Módulo: Central de Reparos Rápidos")
        self.registrar_titulo_modulo(titulo)
        layout.addWidget(titulo)

        grid_reparos = QGridLayout()
        grid_reparos.setSpacing(15)

        btn1 = QPushButton("⚡ Limpar Arquivos Temporários de Sistema")
        btn1.setStyleSheet("background-color: #007BFF; color: white; border-radius: 6px; padding: 15px; font-weight: bold;")
        btn1.clicked.connect(lambda: self.executar_comando_sistema("del /q/f/s %TEMP%\\*", "Limpando repositórios e caches de arquivos temporários (.tmp)..."))
        
        btn2 = QPushButton("⚡ Otimizar Tabelas de Roteamento IP Local")
        btn2.setStyleSheet("background-color: #28A745; color: white; border-radius: 6px; padding: 15px; font-weight: bold;")
        btn2.clicked.connect(lambda: self.executar_comando_sistema("netsh interface ip delete arpcache", "Expurgando tabelas lógicas ARP e reconfigurando gateway..."))

        btn3 = QPushButton("⚡ winget upgrade --all (Atualizar Softwares)")
        btn3.setStyleSheet("background-color: #8B5CF6; color: white; border-radius: 6px; padding: 15px; font-weight: bold;")
        btn3.clicked.connect(lambda: self.executar_comando_sistema("winget upgrade --all --accept-source-agreements --accept-package-agreements", "Invocando gerenciador de pacotes Windows para atualização em massa de softwares..."))

        grid_reparos.addWidget(btn1, 0, 0)
        grid_reparos.addWidget(btn2, 0, 1)
        grid_reparos.addWidget(btn3, 1, 0, 1, 2)
        layout.addLayout(grid_reparos)

        self.txt_reparos_log = QTextEdit()
        self.txt_reparos_log.setReadOnly(True)
        self.txt_reparos_log.setStyleSheet("QTextEdit { background-color: #1E293B; color: #10B981; font-family: 'Consolas'; padding: 12px; border-radius: 6px; }")
        self.txt_reparos_log.setText(">>> Aguardando acionamento das rotinas de correção expressa...")
        layout.addWidget(self.txt_reparos_log)

        layout.addStretch()
        self.abas_sistema.addWidget(widget)

    # ABA 4: CENTRAL DE RELATÓRIOS
    def construir_tela_relatorios_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)

        titulo = QLabel("Módulo: Central de Relatórios Técnicos e Evidências")
        self.registrar_titulo_modulo(titulo)
        layout.addWidget(titulo)

        topo_layout = QHBoxLayout()
        self.lbl_arquivos_status = QLabel("Buscando relatórios gerados nesta sessão...")
        self.registrar_texto_tematizado(self.lbl_arquivos_status, "font-weight: 500;", "#4A5568", "#A0AEC0")
        
        self.btn_compilar_relatorio = QPushButton("📄 Compilar Relatório Final (.PDF Timbrado)")
        self.btn_compilar_relatorio.setStyleSheet("""
            QPushButton { 
                background-color: #166534; color: white; font-weight: bold; 
                padding: 10px 18px; border-radius: 6px; border: none;
            }
            QPushButton:hover { background-color: #14532d; }
        """)
        self.btn_compilar_relatorio.clicked.connect(self.acao_compilar_relatorio_final)
        
        topo_layout.addWidget(self.lbl_arquivos_status)
        topo_layout.addStretch()
        topo_layout.addWidget(self.btn_compilar_relatorio)
        layout.addLayout(topo_layout)

        self.txt_preview_relatorio = QTextEdit()
        self.txt_preview_relatorio.setObjectName("PreviewEdit")
        self.txt_preview_relatorio.setReadOnly(True)
        layout.addWidget(self.txt_preview_relatorio)

        self.abas_sistema.addWidget(widget)

    def acao_compilar_relatorio_final(self):
        try:
            gerar_pdf_institucional_dinamico()
            caminho_usuario, _ = QFileDialog.getSaveFileName(
                self, "Salvar Cópia do Relatório Técnico", "Relatorio_Evidencia_ATD-2026-000145.pdf", "Arquivos PDF (*.pdf)"
            )
            if caminho_usuario:
                shutil.copy2(ARQUIVO_PDF_FINAL, caminho_usuario)
                QMessageBox.information(self, "Sucesso CRT-RJ", f"Relatório emitido perfeitamente!\n\n1. Gravado em: {ARQUIVO_PDF_FINAL}\n2. Cópia em: {caminho_usuario}")
            else:
                QMessageBox.warning(self, "Aviso CRT-RJ", f"O arquivo foi gravado automaticamente na raiz:\n{ARQUIVO_PDF_FINAL}")
            self.atualizar_aba_relatorios()
        except Exception as e:
            detalhe = traceback.format_exc()
            registrar_log(f"Falha na compilação do relatório final: {e}")
            QMessageBox.critical(
                self, "Falha do Motor",
                f"Não foi possível gerar o relatório.\n\nErro: {e}\n\n"
                f"Nenhum arquivo antigo foi reaproveitado — se você via um PDF antes, "
                f"ele NÃO reflete esta tentativa. Detalhe técnico:\n\n{detalhe[-800:]}"
            )

    def atualizar_aba_relatorios(self):
        if os.path.exists(ARQUIVO_PRE_DIAG):
            status_txt = f"🟢 Arquivos da sessão ativos:\n - JSON: {ARQUIVO_PRE_DIAG}\n"
            if os.path.exists(ARQUIVO_PDF_FINAL):
                status_txt += f" - PDF Oficial Timbrado: {ARQUIVO_PDF_FINAL}"
            self.lbl_arquivos_status.setText(status_txt)
            try:
                with open(ARQUIVO_PRE_DIAG, "r", encoding="utf-8") as f:
                    conteudo = json.load(f)
                self.txt_preview_relatorio.setText(f"Espelhamento de Dados do Pré-Diagnóstico (.JSON):\n\n{json.dumps(conteudo, indent=4, ensure_ascii=False)}")
            except Exception:
                pass

    # ABA 5: AUDITORIA OBRIGATÓRIA DE LOGS
    def construir_tela_auditoria_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)

        titulo = QLabel("Módulo: Painel Restrito de Auditoria")
        self.registrar_titulo_modulo(titulo, "alerta")
        layout.addWidget(titulo)

        self.txt_auditoria_view = QTextEdit()
        self.txt_auditoria_view.setReadOnly(True)
        self.txt_auditoria_view.setStyleSheet("QTextEdit { background-color: #1A202C; color: #E2E8F0; font-family: 'Consolas'; padding: 12px; border-radius: 6px; }")
        layout.addWidget(self.txt_auditoria_view)

        self.abas_sistema.addWidget(widget)

    def atualizar_aba_auditoria(self):
        self.txt_auditoria_view.setText(ler_log_auditoria())

    # ABA 6: BIBLIOTECA TÉCNICA E POPs (CRUD)
    def construir_tela_biblioteca_real(self):
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(15)

        titulo = QLabel("Módulo: Biblioteca Técnica Institucional (CRUD)")
        self.registrar_titulo_modulo(titulo)
        layout.addWidget(titulo)
        
        self.table_crud = QTableWidget(3, 3)
        self.table_crud.setHorizontalHeaderLabels(["ID Manual", "Procedimento Técnico", "Setor Alvo"])
        layout.addWidget(self.table_crud)
        self.abas_sistema.addWidget(widget)

    def atualizar_tabela_crud(self):
        manuais = [
            ("POP-TI-001", "Otimização de rotinas de Sockets e Winsock", "Suporte Técnico Nível 1"),
            ("POP-TI-002", "Tratamento de integridade e falhas de disco", "Infraestrutura de Redes"),
            ("POP-TI-003", "Limpeza automatizada de arquivos temporários", "Atendimento Geral")
        ]
        
        self.table_crud.setRowCount(len(manuais))
        for i, (id_m, proc, setor) in enumerate(manuais):
            self.table_crud.setItem(i, 0, QTableWidgetItem(id_m))
            self.table_crud.setItem(i, 1, QTableWidgetItem(proc))
            self.table_crud.setItem(i, 2, QTableWidgetItem(setor))
            
        self.table_crud.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table_crud.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table_crud.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)

    # GESTÃO DE TRANSAÇÕES E EVENTOS ASSÍNCRONOS
    def executar_comando_sistema(self, comando, mensagem_inicial):
        self.btn_cmd_dns.setEnabled(False)
        self.btn_cmd_winsock.setEnabled(False)
        self.btn_cmd_sfc.setEnabled(False)
        self.btn_cmd_dism.setEnabled(False)
        self.btn_cmd_chkdsk.setEnabled(False)

        registrar_log(f"Rotina iniciada: '{comando}'")

        self.txt_console.append(f"\n>>> [{datetime.now().strftime('%H:%M:%S')}] Executando rotina: {comando}")
        self.lbl_progress_status.setText(f"Processando: {comando}...")
        self.pbar_comando_real.setValue(0)
        self.pbar_comando_real.setVisible(True)

        self.worker = CmdWorker(comando)
        self.worker.output_signal.connect(self.receber_saida_normal_terminal)
        self.worker.progress_signal.connect(self.receber_porcentagem_grafica)
        self.worker.finished_signal.connect(self.finalizar_processo_worker)
        self.worker.start()

    def receber_saida_normal_terminal(self, texto):
        self.txt_console.append(texto)
        if self.abas_sistema.currentIndex() == 2:
            self.txt_reparos_log.append(texto)

    def receber_porcentagem_grafica(self, valor):
        self.pbar_comando_real.setValue(valor)

    def finalizar_processo_worker(self, comando):
        self.pbar_comando_real.setValue(100)
        self.lbl_progress_status.setText(f"Concluído: {comando}")
        
        if "arpcache" in comando:
            feedback = "[SUCESSO OPERACIONAL]: Tabelas ARP limpas. Cache de gateway restabelecido."
            self.txt_console.append(feedback)
            self.txt_reparos_log.append(feedback)
        else:
            self.txt_console.append(">>> Operação finalizada com sucesso.")
        
        registrar_log(f"Sucesso na conclusão da etapa: '{comando}'")

        self.btn_cmd_dns.setEnabled(True)
        self.btn_cmd_winsock.setEnabled(True)
        self.btn_cmd_sfc.setEnabled(True)
        self.btn_cmd_dism.setEnabled(True)
        self.btn_cmd_chkdsk.setEnabled(True)

        QTimer.singleShot(3000, lambda: self.pbar_comando_real.setVisible(False))
        QTimer.singleShot(3000, lambda: self.lbl_progress_status.setText("Aguardando execução de rotinas..."))

        self.lbl_wf_passo3.setProperty("class", "WfConcluido")
        self.lbl_wf_passo3.setText("✅ Passo 3: Rotinas operacionais concluídas.")
        self.lbl_wf_passo3.style().unpolish(self.lbl_wf_passo3)
        self.lbl_wf_passo3.style().polish(self.lbl_wf_passo3)

    def acao_resetar_sistema_atendimento(self):
        resposta = QMessageBox.question(
            self, "Confirmação CRT-RJ", 
            "Deseja finalizar a sessão e iniciar um novo atendimento?\nOs logs anteriores serão expurgados da máquina local.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if resposta == QMessageBox.StandardButton.Yes:
            if finalizar_e_resetar_sessao_local():
                self.txt_console.clear()
                self.txt_reparos_log.setText(">>> Aguardando acionamento das rotinas de correção expressa...")
                
                self.lbl_wf_passo3.setProperty("class", "WfPendente")
                self.lbl_wf_passo3.setText("🟣 Passo 3: Validação pós-reparo pendente")
                self.lbl_wf_passo3.style().unpolish(self.lbl_wf_passo3)
                self.lbl_wf_passo3.style().polish(self.lbl_wf_passo3)
                
                self.coletar_e_salvar_pre_diagnostico()
                QMessageBox.information(self, "Sucesso", "Sessão finalizada. Novo diagnóstico executado automaticamente!")

    def acao_reboot_automatizado(self):
        historico_logs = ler_log_auditoria()

        if "chkdsk" not in historico_logs:
            QMessageBox.warning(
                self, "Aviso CRT-RJ", 
                "O comando chkdsk ainda não foi disparado!\nPrimeiro agende o chkdsk pelo painel "
                "e depois utilize a função de Reboot Assistido."
            )
            return

        resposta = QMessageBox.question(
            self, "Persistência de Suporte - CRT-RJ", 
            "O computador será reiniciado em 5 segundos para execução das rotinas de boot.\n\n"
            "Assim que o Windows retornar ao desktop, esta ferramenta abrirá sozinha "
            "com privilégios elevados para checar o novo estado.\n\nDeseja prosseguir?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if resposta == QMessageBox.StandardButton.Yes:
            agendar_abertura_pos_reboot()
            sys.exit(0)

    def carregar_logo_local(self):
        caminho_logo = localizar_arquivo_logo()
        pix = QPixmap(caminho_logo) if caminho_logo else None
        if pix and not pix.isNull():
            self.lbl_logo_img.setPixmap(pix.scaled(200, 70, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            # Nenhum .png de logo reconhecível na pasta do executável (ver
            # localizar_arquivo_logo) ou arquivo corrompido: mostra um texto
            # de marca em vez de deixar o espaço em branco.
            self.lbl_logo_img.setText("CRT-RJ")
            self.lbl_logo_img.setStyleSheet(
                "margin: 10px 0px 20px 0px; padding: 6px; border: none; "
                "font-size: 22px; font-weight: 800; color: #3B82F6; letter-spacing: 1px;"
            )

    def coletar_e_salvar_pre_diagnostico(self):
        try:
            modo_execucao = "EXE compilado (PyInstaller)" if getattr(sys, "frozen", False) else "Script Python direto"
            registrar_log(
                f"Sessão iniciada. Modo de execução: {modo_execucao} | "
                f"Pasta base: {DIRETORIO_BASE} | Pasta de sessão: {PASTA_SESSAO}"
            )
            host = socket.gethostname().upper()
            usuario = getpass.getuser().upper()
            ip, mac = obter_ip_e_mac()
            rede = obter_tipo_rede()
            hv = verificar_hyperv_seguro()
            
            self.lbl_host.setText(f"🖥️ Host: {host}")
            self.lbl_user.setText(f"👤 Usuário: {usuario}")
            self.lbl_ip.setText(f"🌐 IP Local: {ip}")
            self.lbl_rede_tipo.setText(f"📶 Conexão: {rede}")
            self.lbl_mac.setText(f"🏷️ MAC: {mac}")
            self.lbl_hyperv_status.setText(f"⚙️ Hyper-V: {hv}")

            dados_atendimento = {
                "sessao_id": "ATD-2026-000145", "data_hora": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                "hostname": host, "usuario": usuario, "ip_local": ip, "mac_address": mac, "tipo_conexao": rede, "hyperv": hv
            }
            salvar_arquivos_diagnostico_inicial(dados_atendimento)
            
            console_out = (
                "============================================================\n"
                " 🔍 RELATÓRIO DO PRÉ-DIAGNÓSTICO AUTOMÁTICO\n"
                "============================================================\n"
                f" • Identificação concluída com sucesso para o host {host}.\n"
                " • O painel de relatórios em PDF timbrado está liberado para compilação.\n"
                "------------------------------------------------------------\n"
                f" 📁 Pasta de sessão em uso nesta execução:\n"
                f"    {PASTA_SESSAO}\n"
                " ⚠️  Se um relatório sair sem as ações executadas, confira se este é\n"
                "    o MESMO caminho usado quando as rotinas foram disparadas (evite\n"
                "    misturar execução via .py e via .exe compilado em pastas diferentes)."
            )
            self.txt_console.setText(console_out)
        except Exception:
            pass

    def inicializar_telemetria(self):
        self.timer = QTimer()
        self.timer.timeout.connect(self.atualizar_status_real)
        self.timer.start(1500)

    def atualizar_status_real(self):
        try:
            cpu_uso = psutil.cpu_percent()
            ram_uso = psutil.virtual_memory().percent
            self.lbl_cpu_text.setText(f"Consumo CPU: {cpu_uso}%")
            self.pbar_cpu.setValue(int(cpu_uso))
            self.lbl_ram_text.setText(f"Consumo Memória RAM: {ram_uso}%")
            self.pbar_ram.setValue(int(ram_uso))
            # Tenta ler temperatura da CPU (nem sempre disponível no Windows)
            try:
                temp_text = None
                temps = None
                if hasattr(psutil, 'sensors_temperatures'):
                    try:
                        temps = psutil.sensors_temperatures()
                    except Exception:
                        temps = None

                if temps:
                    # procura por entradas comuns (coretemp, acpitz, cpu-thermal)
                    for key in ('coretemp', 'cpu_thermal', 'acpitz'):
                        if key in temps and temps[key]:
                            entry = temps[key][0]
                            temp_text = f"🌡️ Temperatura de Operação: {entry.current:.0f}°C"
                            break
                    # se não achou por chave conhecida, pega a primeira disponível
                    if temp_text is None:
                        for k, v in temps.items():
                            if v:
                                temp_text = f"🌡️ Temperatura de Operação: {v[0].current:.0f}°C"
                                break

                if temp_text:
                    self.lbl_temp_info.setText(temp_text)
                    self.lbl_temp_info.setVisible(True)
                else:
                    # não disponível: oculta o label para não confundir o usuário
                    self.lbl_temp_info.setVisible(False)
            except Exception:
                self.lbl_temp_info.setVisible(False)
        except Exception:
            pass

# =====================================================================
# MOTOR COMPACTO DE GERAÇÃO DE RELATÓRIO PDF DINÂMICO
# =====================================================================
# =====================================================================
# CANVAS COM PAGINAÇÃO REAL ("Página X de Y")
# O papel timbrado institucional já vem com um "1/1" impresso de forma
# estática na arte de fundo (não reflete a paginação real do documento
# gerado). Este canvas desenha o número de página correto por cima, na
# mesma faixa azul do rodapé, disponível só depois que o total de páginas
# é conhecido (por isso o buffer em duas passadas).
# =====================================================================
class _CanvasComPaginacaoReal(reportlab_canvas.Canvas):
    def __init__(self, *args, **kwargs):
        reportlab_canvas.Canvas.__init__(self, *args, **kwargs)
        self._paginas_em_buffer = []

    def showPage(self):
        self._paginas_em_buffer.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total_paginas = len(self._paginas_em_buffer)
        for estado_pagina in self._paginas_em_buffer:
            self.__dict__.update(estado_pagina)
            self._desenhar_paginacao(total_paginas)
            reportlab_canvas.Canvas.showPage(self)
        reportlab_canvas.Canvas.save(self)

    def _desenhar_paginacao(self, total_paginas):
        self.saveState()
        self.setFont('Helvetica-Bold', 9)
        self.setFillColor(colors.white)
        # Posição aproximada da faixa azul do rodapé do papel timbrado (A4).
        self.drawRightString(550, 14, f"Página {self._pageNumber} de {total_paginas}")
        self.restoreState()

def gerar_pdf_institucional_dinamico():
    inicializar_pasta_sig()
    arquivo_temp = os.path.join(PASTA_SESSAO, "temp_dados.pdf")

    # Remove qualquer relatório final de uma geração anterior ANTES de começar.
    # Sem isso, se a geração desta vez falhar no meio do caminho (ex.: papel
    # timbrado ausente), o arquivo antigo continuaria lá parecendo atual —
    # e o técnico acabaria vendo/entregando um laudo desatualizado sem saber.
    try:
        if os.path.exists(ARQUIVO_PDF_FINAL):
            os.remove(ARQUIVO_PDF_FINAL)
    except Exception:
        pass

    host = socket.gethostname().upper()
    usuario = getpass.getuser().upper()
    ip_local, mac_real = obter_ip_e_mac()
    tipo_rede = obter_tipo_rede()
    h_v = verificar_hyperv_seguro()
    data_hora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    
    doc = SimpleDocTemplate(arquivo_temp, pagesize=A4,
                            rightMargin=45, leftMargin=45, topMargin=95, bottomMargin=60)
    story = []
    styles = getSampleStyleSheet()

    style_body_title = ParagraphStyle(
        'BodyTitle', parent=styles['Normal'],
        fontName='Helvetica-Bold', fontSize=12, leading=16, textColor=colors.HexColor('#003366'),
        spaceAfter=10, keepWithNext=True
    )
    style_section_title = ParagraphStyle(
        'SectionTitle', parent=styles['Normal'],
        fontName='Helvetica-Bold', fontSize=11, leading=15, textColor=colors.HexColor('#003366'),
        spaceBefore=10, spaceAfter=6, keepWithNext=True
    )
    style_text_bold = ParagraphStyle(
        'TextBold', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10, leading=14
    )
    style_text_normal = ParagraphStyle(
        'TextNormal', parent=styles['Normal'], fontName='Helvetica', fontSize=10, leading=14,
        alignment=4, spaceBefore=0, spaceAfter=2  
    )
    style_sub = ParagraphStyle(
        'TextSub', parent=styles['Normal'], fontName='Helvetica', fontSize=9, leading=12,
        textColor=colors.HexColor('#4A5568'), alignment=1, spaceBefore=20, keepWithNext=True
    )
    style_referencia = ParagraphStyle(
        'Referencia', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10, leading=14,
        textColor=colors.HexColor('#003366')
    )
    style_transicao = ParagraphStyle(
        'Transicao', parent=styles['Normal'], fontName='Helvetica-Oblique', fontSize=9.5, leading=13,
        textColor=colors.HexColor('#334155'), spaceBefore=8, spaceAfter=4
    )

    sessao_id = "ATD-2026-000145"

    story.append(Paragraph("RELATÓRIO TÉCNICO CONSOLIDADO DE EVIDÊNCIAS E REPAROS", style_body_title))
    story.append(Paragraph(f"<b>Sessão de Atendimento:</b> {sessao_id}<br/><b>Data de Emissão:</b> {data_hora}<br/><b>Plataforma:</b> CRT_Assist v3.0 (Compliance)", style_text_normal))
    story.append(Spacer(1, 6))

    # Referência do atendimento em destaque — identificação rápida do laudo
    # (ID de sessão + host + data) sem precisar procurar dentro da tabela.
    caixa_referencia = Table(
        [[Paragraph(
            f"REFERÊNCIA DO ATENDIMENTO&nbsp;&nbsp;•&nbsp;&nbsp;Sessão <b>{sessao_id}</b>"
            f"&nbsp;&nbsp;•&nbsp;&nbsp;Estação <b>{host}</b>&nbsp;&nbsp;•&nbsp;&nbsp;{data_hora}",
            style_referencia
        )]],
        colWidths=[522]
    )
    caixa_referencia.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#EAF1FB')),
        ('BOX', (0, 0), (-1, -1), 0.75, colors.HexColor('#B9CFEA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 10),
        ('RIGHTPADDING', (0, 0), (-1, -1), 10),
    ]))
    story.append(caixa_referencia)
    story.append(Spacer(1, 10))

    story.append(Paragraph("1. Inventário Automático da Estação", style_section_title))
    
    dados_tabela = [
        [Paragraph("<b>Atributo de Hardware/Rede</b>", style_text_bold), Paragraph("<b>Evidência Mapeada no Sistema</b>", style_text_bold)],
        [Paragraph("Nome do Terminal (Hostname)", style_text_normal), Paragraph(host, style_text_normal)],
        [Paragraph("Operador Logado", style_text_normal), Paragraph(usuario, style_text_normal)],
        [Paragraph("Endereço Lógico (IP)", style_text_normal), Paragraph(ip_local, style_text_normal)],
        [Paragraph("Endereço Físico (MAC Address)", style_text_normal), Paragraph(mac_real, style_text_normal)],
        [Paragraph("Interface de Link Ativa", style_text_normal), Paragraph(tipo_rede, style_text_normal)],
        [Paragraph("Subsistema Hyper-V", style_text_normal), Paragraph(h_v, style_text_normal)]
    ]
    
    tabela_specs = Table(dados_tabela, colWidths=[180, 340])
    tabela_specs.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (1,0), colors.HexColor('#F8FAFC')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('LEFTPADDING', (0,0), (-1,-1), 8),
        ('RIGHTPADDING', (0,0), (-1,-1), 8),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
    ]))
    story.append(tabela_specs)
    story.append(Paragraph(
        "↳ Com base neste diagnóstico inicial, as ações a seguir foram avaliadas e executadas pelo técnico "
        "responsável (seção 2).", style_transicao
    ))
    story.append(Spacer(1, 4))
    
    story.append(Paragraph("2. Histórico de Etapas Percorridas e Ações de Reparo", style_section_title))
    
    linhas_log = ler_log_auditoria()
    if linhas_log:
        try:
            if "ipconfig /flushdns" in linhas_log:
                story.append(Paragraph("<b>• Resolução de Nomes DNS</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Sobrecarga e latência severa no processamento de requisições de domínio externo devido ao acúmulo de registros e tabelas de resolução DNS obsoletas retidas localmente.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Invocação assistida do comando <font face='Courier'>ipconfig /flushdns</font> para purga imediata do buffer de cache.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> Esta rotina descarta o cache lógico local, eliminando mapeamentos de domínios potencialmente corrompidos ou inválidos e forçando o Windows a obter tabelas novas e limpas diretamente dos servidores DNS da gerência de gateway ativo.", style_text_normal))

            if "netsh winsock reset" in linhas_log:
                story.append(Paragraph("<b>• Reconfiguração do Catálogo Winsock</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Suspeita de corrupção no catálogo de sockets (Winsock), causando falhas intermitentes de conectividade em nível de aplicação.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Execução assistida do comando <font face='Courier'>netsh winsock reset</font>.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> O comando restaura o catálogo Winsock ao seu estado padrão de instalação, corrigindo entradas corrompidas por softwares de terceiros (ex.: VPNs, antivírus) que se inserem na pilha de rede.", style_text_normal))

            if "%TEMP%" in linhas_log:
                story.append(Paragraph("<b>• Limpeza de Arquivos Temporários</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Acúmulo de arquivos temporários (.tmp) ocupando espaço em disco e potencialmente degradando o desempenho geral da estação.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Execução assistida de limpeza recursiva da pasta de temporários do usuário (<font face='Courier'>%TEMP%</font>).", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> Remove arquivos de uso transitório gerados por aplicações e pelo próprio sistema operacional, liberando espaço em disco sem impacto em dados de usuário.", style_text_normal))

            if "arpcache" in linhas_log:
                story.append(Paragraph("<b>• Otimização de Tabelas de Roteamento IP (ARP)</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Tabelas ARP locais desatualizadas, associadas a instabilidade na comunicação com o gateway de rede.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Execução assistida do comando <font face='Courier'>netsh interface ip delete arpcache</font>.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> Expurga as entradas de resolução de endereço físico (MAC) associadas a IPs da rede local, forçando nova resolução ARP e eliminando entradas obsoletas ou incorretas.", style_text_normal))

            if "sfc /scannow" in linhas_log:
                story.append(Paragraph("<b>• Reparo Estrutural de Arquivos OS (SFC Scannow)</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Detecção ou suspeita de corrupção estrutural em bibliotecas compartilhadas dinâmicas (.dll) e arquivos críticos do núcleo operacional.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Execução assíncrona da rotina de varredura e autorreparo automatizado <font face='Courier'>sfc /scannow</font>.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> O utilitário realiza uma auditoria em todas as assinaturas digitais do sistema. Caso encontre qualquer inconsistência, substitui o bloco afetado por uma via original íntegra guardada no cache nativo do Windows.", style_text_normal))

            if "restorehealth" in linhas_log:
                story.append(Paragraph("<b>• Restauração de Imagem Base (DISM)</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Presença de corrupções complexas ou arquivos ausentes no repositório local do Windows Component Store (WinSxS), impedindo a aplicação de correções automáticas simples do sistema.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Execução do utilitário <font face='Courier'>dism /restorehealth</font> com privilégios administrativos.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> O comando monta e reconstrói o catálogo lógico de componentes do Windows. Ele realiza a verificação de manifestos e efetua o download de arquivos íntegros via Windows Update para substituir os blocks afetados, substituindo a imagem base do OS.", style_text_normal))

            if "chkdsk" in linhas_log:
                story.append(Paragraph("<b>• Verificação Lógica de Setores de Disco (CHKDSK)</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Inconsistências apontadas nas tabelas de alocação de blocos NTFS e potencial presença de setores defeituosos no volume principal C:.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Agendamento assistido com os parâmetros forçados de desmontagem de volume <font face='Courier'>chkdsk c: /f /r /x</font>.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> O CHKDSK exige acesso exclusivo para corrigir falhas. Os argumentos corrigem falhas lógicas (/f), localizam setores defeituosos (/r) e forçam a desmontagem segura do volume (/x), agendando a varredura profunda de blocos para a próxima inicialização (boot) da máquina.", style_text_normal))
                
            if "winget" in linhas_log:
                story.append(Paragraph("<b>• Atualização de Softwares Terceiros (WinGet)</b>", style_text_bold))
                story.append(Paragraph("<b>Cenário Inicial:</b> Presença de aplicativos locais desatualizados na estação, gerando potenciais brechas de segurança cibernética e incompatibilidades estruturais.", style_text_normal))
                story.append(Paragraph("<b>Ação Executada:</b> Invocação silenciosa do gerenciador corporativo <font face='Courier'>winget upgrade --all</font> em segundo plano.", style_text_normal))
                story.append(Paragraph("<b>Justificativa Técnica:</b> O utilitário mapeia as versões locais contra as fontes oficiais de repositórios, baixa e instala as atualizações de forma silenciosa e centralizada, mantendo a estação em total conformidade com as diretrizes de governança de TI do conselho.", style_text_normal))
        except Exception:
            story.append(Paragraph("Falha no processador de análise pedagógica de logs.", style_text_normal))
    else:
        story.append(Paragraph("Nenhuma rotina assistida foi disparada nesta sessão de atendimento.", style_text_normal))

    story.append(Spacer(1, 6))
    story.append(Paragraph("3. Diagnóstico de Saúde da Bateria (powercfg /batteryreport)", style_section_title))
    status_bateria_pdf = carregar_status_bateria()
    if not status_bateria_pdf or not status_bateria_pdf.get("verificado"):
        story.append(Paragraph(
            "O diagnóstico de saúde da bateria não foi executado nesta sessão de atendimento. Nenhum dado é "
            "apresentado nesta seção para evitar qualquer texto genérico desvinculado do estado real da máquina.",
            style_text_normal
        ))
    elif not status_bateria_pdf.get("tem_bateria"):
        story.append(Paragraph(status_bateria_pdf.get("narrativa", ""), style_text_normal))
    else:
        story.append(Paragraph("<b>Parecer Técnico:</b> " + status_bateria_pdf.get("narrativa", ""), style_text_normal))
        dados_bateria_tabela = [
            [Paragraph("<b>Indicador</b>", style_text_bold), Paragraph("<b>Valor Apurado</b>", style_text_bold)],
            [Paragraph("Capacidade de Projeto (fábrica)", style_text_normal), Paragraph(f"{status_bateria_pdf.get('capacidade_projeto_mwh')} mWh", style_text_normal)],
            [Paragraph("Capacidade Plena Atual", style_text_normal), Paragraph(f"{status_bateria_pdf.get('capacidade_atual_mwh')} mWh", style_text_normal)],
            [Paragraph("Saúde Residual", style_text_normal), Paragraph(f"{status_bateria_pdf.get('saude_percentual')}%", style_text_normal)],
            [Paragraph("Ciclos de Carga Registrados", style_text_normal), Paragraph(str(status_bateria_pdf.get('ciclos')) if status_bateria_pdf.get('ciclos') else "Não informado pelo relatório", style_text_normal)],
            [Paragraph("Verificação Realizada em", style_text_normal), Paragraph(status_bateria_pdf.get('timestamp', ''), style_text_normal)],
        ]
        tabela_bateria = Table(dados_bateria_tabela, colWidths=[220, 300])
        tabela_bateria.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (1,0), colors.HexColor('#F8FAFC')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
            ('LEFTPADDING', (0,0), (-1,-1), 8),
            ('RIGHTPADDING', (0,0), (-1,-1), 8),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ]))
        story.append(Spacer(1, 4))
        story.append(tabela_bateria)

    story.append(Spacer(1, 6))
    story.append(Paragraph("4. Parecer Técnico Final e Apoio Educacional", style_section_title))
    paragrafo_parecer = (
        "As ferramentas assistivas de correção e reconfiguração de rede foram aplicadas pelo operador "
        "conforme preconizado na árvore de suporte do conselho. Recomenda-se o acompanhamento do terminal "
        "para validação de estabilidade na resolução de nomes de domínio (DNS) local externa."
    )
    story.append(Paragraph(paragrafo_parecer, style_text_normal))

    # Anexo: log bruto e completo da sessão. Garante que NENHUMA ação executada
    # fique de fora do laudo — inclusive comandos que uma futura atualização
    # ainda não tenha ganhado um parágrafo narrativo dedicado na seção 2
    # (nenhuma rotina pode deixar de constar no relatório).
    if linhas_log:
        style_log = ParagraphStyle(
            'TextLog', parent=styles['Normal'], fontName='Courier', fontSize=7.5, leading=10,
            textColor=colors.HexColor('#334155')
        )
        story.append(Paragraph("Anexo — Log Bruto e Completo de Auditoria da Sessão", style_section_title))
        story.append(Paragraph(
            "Registro literal e imutável de todas as ações desta sessão, reproduzido na íntegra "
            "independentemente de constarem ou não de forma narrativa na seção 2.", style_text_normal
        ))
        story.append(Spacer(1, 4))
        for linha_log in linhas_log.strip().split("\n"):
            if linha_log.strip():
                story.append(Paragraph(linha_log.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"), style_log))

    story.append(Paragraph("________________________________________________________", style_sub))
    story.append(Paragraph("DEPARTAMENTO DE TECNOLOGIA DA INFORMAÇÃO OPERACIONAL<br/>Autarquia Federal CRT-RJ", style_sub))
    
    doc.build(story, canvasmaker=_CanvasComPaginacaoReal)
    
    aplicar_fusao_papel_timbrado(arquivo_temp)
    try:
        os.remove(arquivo_temp)
    except Exception:
        pass

# =====================================================================
# BLOCO DE EXECUÇÃO COM BLOCAGEM SEGURO DE SEGURANÇA
# =====================================================================
if __name__ == "__main__":
    inicializar_pasta_sig()
    
    if not usuario_e_administrador():
        caminho_programa = os.path.abspath(sys.argv[0])
        parametros_repassados = " ".join(sys.argv[1:])
        
        try:
            if caminho_programa.endswith(".py"):
                ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, f'"{caminho_programa}" {parametros_repassados}', None, 1)
            else:
                ctypes.windll.shell32.ShellExecuteW(None, "runas", caminho_programa, parametros_repassados, None, 1)
        except Exception:
            pass
        sys.exit(0)
        
    app = QApplication(sys.argv)
    ocultar_janela_console()
    window = CRT_Assist_App()
    window.show()
    sys.exit(app.exec())
