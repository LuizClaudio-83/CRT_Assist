"""
Gera o executável portátil do CRT_Assist (arquivo único, pronto para pendrive).

Uso (PowerShell, na pasta do projeto, com o .venv ativo):
    python build_exe.py

Saída: dist\\CRT_Assist.exe — contém logo, papel timbrado e todas as bibliotecas.
Requer na pasta do projeto: logo_crtrj.png e "PAPEL TIMBRADO ATUALIZADO_09_2025.pdf".
"""
import os
import re
import subprocess
import sys

from PIL import Image, ImageDraw, ImageFont

RAIZ = os.path.dirname(os.path.abspath(__file__))
PASTA_RECURSOS = os.path.join(RAIZ, "build", "recursos")
ARQ_ICONE = os.path.join(PASTA_RECURSOS, "crt_assist.ico")
ARQ_VERSAO = os.path.join(RAIZ, "build", "recursos", "versao_info.txt")
OBRIGATORIOS = ["logo_crtrj.png", "PAPEL TIMBRADO ATUALIZADO_09_2025.pdf", "main.py", "main.spec"]


def versao_app():
    with open(os.path.join(RAIZ, "main.py"), encoding="utf-8") as f:
        m = re.search(r'^VERSAO_APP\s*=\s*"([\d.]+)"', f.read(), re.MULTILINE)
    return m.group(1) if m else "1.0"


def _fonte(tamanho):
    pasta = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    for nome in ("segoeuib.ttf", "arialbd.ttf"):
        try:
            return ImageFont.truetype(os.path.join(pasta, nome), tamanho)
        except OSError:
            continue
    return ImageFont.load_default()


def gerar_icone():
    """Quadrado arredondado azul institucional com 'CRT' / 'RJ' em branco."""
    lado = 256
    img = Image.new("RGBA", (lado, lado), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((8, 8, lado - 8, lado - 8), radius=52, fill=(0, 94, 168, 255))
    d.rounded_rectangle((8, 150, lado - 8, lado - 8), radius=52, fill=(0, 61, 117, 255))
    d.rectangle((8, 150, lado - 8, 180), fill=(0, 61, 117, 255))
    for texto, tam, centro_y in (("CRT", 104, 88), ("RJ", 66, 196)):
        f = _fonte(tam)
        x0, y0, x1, y1 = d.textbbox((0, 0), texto, font=f)
        d.text(((lado - (x1 - x0)) / 2 - x0, centro_y - (y1 - y0) / 2 - y0), texto, font=f, fill="white")
    os.makedirs(PASTA_RECURSOS, exist_ok=True)
    img.save(ARQ_ICONE, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])


def gerar_info_versao(versao):
    partes = (versao.split(".") + ["0", "0", "0", "0"])[:4]
    tupla = ", ".join(str(int(p)) for p in partes)
    texto = f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers=({tupla}), prodvers=({tupla}), mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('041604B0', [
      StringStruct('CompanyName', 'CRT-RJ - Tecnologia da Informacao'),
      StringStruct('FileDescription', 'CRT_Assist - Plataforma de Suporte Tecnico Assistido'),
      StringStruct('FileVersion', '{versao}'),
      StringStruct('InternalName', 'CRT_Assist'),
      StringStruct('LegalCopyright', 'Copyright (c) CRT-RJ. Todos os direitos reservados.'),
      StringStruct('OriginalFilename', 'CRT_Assist.exe'),
      StringStruct('ProductName', 'CRT_Assist'),
      StringStruct('ProductVersion', '{versao}')])]),
    VarFileInfo([VarStruct('Translation', [0x0416, 1200])])
  ]
)
"""
    with open(ARQ_VERSAO, "w", encoding="utf-8") as f:
        f.write(texto)


def main():
    faltando = [a for a in OBRIGATORIOS if not os.path.exists(os.path.join(RAIZ, a))]
    if faltando:
        sys.exit("Arquivos obrigatórios ausentes: " + ", ".join(faltando))
    versao = versao_app()
    gerar_icone()
    gerar_info_versao(versao)
    print(f"Gerando CRT_Assist v{versao}...")
    subprocess.check_call([sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "main.spec"], cwd=RAIZ)
    print(f"\nPronto: {os.path.join(RAIZ, 'dist', 'CRT_Assist.exe')}")


if __name__ == "__main__":
    main()
