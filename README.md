# CRT_Assist

Aplicacao desktop para apoio a diagnosticos e rotinas assistidas de suporte de TI no Windows.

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

## Gerar executavel

Com as dependencias instaladas e os recursos institucionais autorizados disponíveis na pasta do projeto:

```powershell
python -m pip install pyinstaller
pyinstaller main.spec
```

Os dados de `Sessao_Atendimento` sao gerados localmente durante a execucao e nao devem ser versionados nem incluidos na distribuicao.

## Dados locais

O aplicativo coleta hostname, usuario, IP e endereco MAC e grava diagnosticos e logs em `Sessao_Atendimento`. Esses dados podem identificar pessoas ou equipamentos; mantenha a pasta fora do controle de versao e nao publique relatorios reais.