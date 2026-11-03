"""Respaldo con LLM local (Ollama) para facturas con formato no estándar.

El LLM SOLO extrae campos; la validación numérica sigue siendo determinista.
"""
import json
import os
import re

import requests

from .extractors import Factura, parse_date, parse_money

URL = os.environ.get("OLLAMA_URL", "http://localhost:11434")
FILTRO = os.environ.get("OLLAMA_MODELO_FILTRO", "qwen")
MODELO_DEFECTO = os.environ.get("OLLAMA_MODELO_DEFECTO", "qwen2.5:3b")

PROMPT = """Eres un extractor de datos de facturas colombianas. Del texto de la factura devuelve SOLO un JSON con:
numero (string, número o prefijo+número de la factura), fecha_emision (DD/MM/AAAA), nit_emisor (solo dígitos, sin dígito de verificación),
razon_social_emisor, subtotal (número, base sin IVA), iva (número), total (número).
Usa null si un dato no aparece. No inventes valores.

TEXTO:
{texto}"""


def modelos_disponibles() -> list[str]:
    """Solo los modelos de Ollama instalados cuyo nombre contenga FILTRO (por defecto 'qwen')."""
    try:
        r = requests.get(f"{URL}/api/tags", timeout=3)
        todos = [m["name"] for m in r.json().get("models", [])]
    except Exception:
        return []
    filtrados = [m for m in todos if FILTRO.lower() in m.lower()] if FILTRO else todos
    return filtrados or todos


def extraer_factura(base: Factura, texto: str, modelo: str) -> Factura:
    """Completa los campos vacíos de `base` usando el LLM."""
    r = requests.post(
        f"{URL}/api/chat",
        json={"model": modelo, "stream": False, "format": "json", "options": {"temperature": 0},
              "messages": [{"role": "user", "content": PROMPT.format(texto=texto[:7000])}]},
        timeout=180,
    )
    r.raise_for_status()
    d = json.loads(r.json()["message"]["content"])
    num = lambda k: parse_money(str(d[k])) if d.get(k) not in (None, "") else None  # noqa: E731
    base.numero = base.numero or (str(d["numero"]).strip() if d.get("numero") else None)
    base.fecha = base.fecha or parse_date(d.get("fecha_emision"))
    base.nit = base.nit or (re.sub(r"\D", "", str(d["nit_emisor"])) if d.get("nit_emisor") else None)
    base.razon_social = base.razon_social or d.get("razon_social_emisor")
    base.base = base.base if base.base is not None else num("subtotal")
    base.iva = base.iva if base.iva is not None else num("iva")
    base.total = base.total if base.total is not None else num("total")
    base.fuente = "llm"
    return base
