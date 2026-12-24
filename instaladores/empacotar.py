"""Empacota uma pasta de distribuição revisada e gera a lista de desinstalação."""
from pathlib import Path
import argparse
import subprocess
import tempfile


def empacotar(versao, origem, destino, compilador):
    origem = origem.resolve()
    destino = destino.resolve()
    destino.mkdir(parents=True, exist_ok=True)
    executavel = {"Java": "ApropriaHH.exe", "CSharp": "relatorio_cs.exe", "Python": "pythonw.exe"}[versao]
    if not (origem / executavel).is_file() or not (origem / "exemplos").is_dir():
        raise ValueError("Confira o executável e a pasta de exemplos.")
    arquivos = []
    pastas = []
    for item in sorted(origem.rglob("*")):
        relativo = item.relative_to(origem)
        if relativo.parts[0] == "exemplos":
            continue
        nome = str(relativo).replace("/", "\\").replace("$", "$$")
        if item.is_file():
            arquivos.append(f'Delete "$INSTDIR\\{nome}"')
        else:
            pastas.append(f'RMDir "$INSTDIR\\{nome}"')

    saida = destino / f"ApropriaHH-{versao}-Windows-x64.exe"
    with tempfile.TemporaryDirectory() as temporario:
        manifesto = Path(temporario) / "remover.nsh"
        manifesto.write_text("\n".join(arquivos + pastas[::-1]), encoding="utf-8-sig")
        subprocess.run([
            compilador, "-V2", f"-DFONTE={origem}", f"-DSAIDA={saida}",
            f"-DMANIFESTO={manifesto}", f"-D{versao.upper()}",
            str(Path(__file__).resolve().with_name("windows.nsi")),
        ], check=True)
    print(saida)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("versao", choices=["Java", "CSharp", "Python"])
    parser.add_argument("origem", type=Path)
    parser.add_argument("destino", type=Path)
    parser.add_argument("--compilador", default="makensis")
    empacotar(**vars(parser.parse_args()))
