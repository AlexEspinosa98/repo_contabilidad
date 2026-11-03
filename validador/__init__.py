"""Validador de la relación de facturas GF-16 contra los PDF soporte."""
try:
    from dotenv import load_dotenv
    load_dotenv()  # lee ".env" en la raíz del proyecto si existe (ver .env.example)
except ImportError:
    pass
