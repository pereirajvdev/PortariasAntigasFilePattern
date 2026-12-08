"""Ponto de entrada do identificador de portarias de nomeação."""

try:  # Permite executar como script ou como módulo.
    from .rename_appointments import main
except ImportError:
    from rename_appointments import main


if __name__ == "__main__":
    raise SystemExit(main())
