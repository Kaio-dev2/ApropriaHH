"""Regras compartilhadas pelos leitores XML e OpenPyXL."""

import unicodedata


def classificar(cdo: str, descricao: str) -> str:
    # A regra original dá prioridade ao código, mesmo se a descrição citar uma ausência.
    if "-" in cdo:
        return "Apropriada"
    texto = unicodedata.normalize("NFD", f"{cdo} {descricao}".upper())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    if any(palavra in texto for palavra in ("INSS", "FERIA", "FALTA")):
        return "Ausência"
    return "Não apropriada"
