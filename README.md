# CRT_Assist

Aplicacao desktop para apoio a diagnosticos e rotinas assistidas de suporte de TI no Windows.

## Direitos autorais e uso

Copyright (c) 2026 CRT-RJ. Todos os direitos reservados.

Este repositorio e disponibilizado exclusivamente para fins de pesquisa. O acesso ao codigo
nao concede permissao para utiliza-lo em producao, copia-lo, modifica-lo, redistribui-lo ou
utiliza-lo em outro projeto sem autorizacao previa e por escrito do CRT-RJ. Consulte
[LICENSE](./LICENSE) para os termos de uso.

Se o repositorio estiver publico, qualquer pessoa ainda podera visualizar e baixar seu
conteudo. Para restringir o acesso, configure-o como privado e conceda acesso somente a
pessoas autorizadas. O aviso de direitos autorais ajuda a registrar as condicoes de uso,
mas nao impede tecnicamente copias nem substitui orientacao juridica.

## Requisitos

- Windows 10 ou posterior
- Python 3.10 ou posterior

## Instalacao para desenvolvimento

No PowerShell, na pasta do projeto:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python main.py
```

O aplicativo solicita elevacao de privilegios para executar rotinas administrativas do Windows.

## Recursos institucionais

O logo e o papel timbrado nao estao incluidos neste repositorio. Obtenha-os por um canal autorizado e coloque-os na pasta do projeto. O logo e opcional; o arquivo `PAPEL TIMBRADO ATUALIZADO_09_2025.pdf` e necessario para gerar o PDF timbrado. Confirme a autorizacao do titular antes de distribuir esses materiais publicamente.

## Gerar executavel (portatil para pendrive)

Com as dependencias instaladas e os recursos institucionais autorizados (`logo_crtrj.png` e
`PAPEL TIMBRADO ATUALIZADO_09_2025.pdf`) na pasta do projeto:

```powershell
python -m pip install pyinstaller pillow
python build_exe.py
```

Resultado: `dist\CRT_Assist.exe`, arquivo unico com logo, papel timbrado, icone e todas as
bibliotecas embutidos. Basta copiar **somente esse arquivo** para o pendrive. Ao abrir, o
Windows solicita elevacao (UAC).

## Onde os arquivos sao gravados

- **Relatorios emitidos**: `Documentos\CRT_Assist\Relatorios\<ID da sessao>_<estacao>\`, com o
  PDF timbrado, `dados_atendimento.json` (inventario, rotinas, bateria, memoria, parecer e hash
  do log), `auditoria_sistema.log` e, se houver, o relatorio de bateria do Windows.
- **Dados de trabalho** (sessao atual, historico, contador de atendimentos, biblioteca de POPs):
  pasta `CRT_Assist_Dados` ao lado do executavel (no proprio pendrive). Se o local for somente
  leitura, o app usa `Documentos\CRT_Assist\Dados`.

## Seguranca (v3.3)

O app roda como administrador e circula em pendrive; por isso:

- utilitarios do Windows sao chamados sempre pelo caminho absoluto em System32 (o WinGet, pela pasta protegida do pacote oficial);
- a limpeza de `%TEMP%` nao segue links simbolicos nem juncoes;
- o WinGet lista as atualizacoes e so instala apos confirmacao do tecnico;
- PDFs, pastas e o relatorio de bateria sao abertos pelo Explorer, sem elevacao;
- a reabertura pos-reboot usa uma copia verificada do executavel em `Program Files\CRT_Assist_Continuidade`, removida em seguida;
- cada linha do log de auditoria recebe um selo SHA-256 encadeado (verificacao na tela de auditoria, no PDF e no JSON);
- o historico no pendrive e apagado apos 90 dias (LGPD).
- a limpeza do sistema (modulo `limpeza.py`) mostra uma previa por categoria antes de apagar, atinge o perfil do usuario logado (lido do registro HKLM, nunca de variaveis de ambiente), preserva arquivos com menos de 24 h e nao toca a pasta Prefetch.

Detalhes, motivos e riscos residuais: secao 16 do DAR v3.4. Recomenda-se BitLocker To Go no pendrive e assinatura digital do executavel.

## Dados locais

O aplicativo coleta hostname, usuario, IP e endereco MAC e grava diagnosticos e logs em `CRT_Assist_Dados`. Esses dados podem identificar pessoas ou equipamentos; mantenha a pasta fora do controle de versao e nao publique relatorios reais.