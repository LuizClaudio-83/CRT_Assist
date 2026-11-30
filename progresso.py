"""
CRT_Assist — Regras da barra de progresso (sem dependência de interface).

  * Nunca recua: leituras menores que a atual são ignoradas (ex.: WinGet
    reinicia o percentual a cada pacote; DISM recua entre fases).
  * Sem percentual real (valor < 0 antes da primeira leitura) = modo "ocupado"
    (animação contínua), em vez de 0% parado.
  * Tempo decorrido sempre disponível.
  * Tempo restante só quando o percentual vem da própria ferramenta (SFC/DISM)
    e há dados suficientes (>= 5% e >= 10 s de medição); nunca é inventado.
"""
import time

PERCENTUAL_MINIMO_ETA = 5
SEGUNDOS_MINIMOS_ETA = 10


def formatar_duracao(segundos):
    segundos = max(0, int(segundos))
    h, resto = divmod(segundos, 3600)
    m, s = divmod(resto, 60)
    return f"{h:d}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


class Progresso:
    def __init__(self, relogio=time.monotonic):
        self._relogio = relogio
        self.iniciar("")

    def iniciar(self, etapa, estimar_restante=False):
        self.etapa = etapa
        self.estimar_restante = estimar_restante
        self.valor = 0
        self.ocupado = True          # até chegar o primeiro percentual real
        self.inicio = self._relogio()
        self._primeira_leitura = None  # (tempo, valor) para a taxa de avanço
        self.concluido = False

    def atualizar(self, valor):
        """Retorna o valor a exibir, ou None se a leitura deve ser ignorada."""
        if valor is None or valor < 0:
            return None  # etapa sem percentual: mantém o que está na tela
        valor = min(100, int(valor))
        if not self.ocupado and valor <= self.valor:
            return None  # nunca recua
        agora = self._relogio()
        if self._primeira_leitura is None and valor > 0:
            self._primeira_leitura = (agora, valor)
        self.ocupado = False
        self.valor = valor
        return valor

    def definir_etapa(self, texto):
        self.etapa = texto

    def decorrido(self):
        return self._relogio() - self.inicio

    def restante(self):
        """Segundos estimados, ou None quando não há base honesta para estimar."""
        if not self.estimar_restante or self.ocupado or self._primeira_leitura is None:
            return None
        t0, v0 = self._primeira_leitura
        agora = self._relogio()
        if self.valor < PERCENTUAL_MINIMO_ETA or self.valor >= 100 or agora - t0 < SEGUNDOS_MINIMOS_ETA:
            return None
        if self.valor <= v0:
            return None
        taxa = (self.valor - v0) / (agora - t0)  # pontos percentuais por segundo
        return (100 - self.valor) / taxa

    def concluir(self):
        self.concluido = True
        self.ocupado = False
        self.valor = 100

    def texto(self):
        partes = [self.etapa] if self.etapa else []
        partes.append(f"⏱ {formatar_duracao(self.decorrido())}")
        if not self.ocupado and not self.concluido:
            partes.append(f"{self.valor}%")
        r = self.restante()
        if r is not None and not self.concluido:
            partes.append(f"restante ≈ {formatar_duracao(r)}")
        return "  •  ".join(partes)
