"""Extrator de Comprovantes PDF — ponto de entrada.

O código fica no pacote `extrator/`. Este arquivo deve continuar leve: no
Windows, cada processo de leitura de PDF importa este módulo ao iniciar.
"""
import multiprocessing
import os


def main():
    try:
        from extrator.ui.app import main as abrir_janela
        abrir_janela()
    except Exception:
        import traceback
        log_path = os.path.join(os.path.expanduser("~"), "pd7lab_error.txt")
        with open(log_path, "w", encoding="utf-8") as f:
            traceback.print_exc(file=f)
        raise


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()
