import multiprocessing
import os
import socket
import sys
import threading
import time
import webbrowser

# Asegurar que PyInstaller detecte e incluya todos los módulos del proyecto
import procesador_bd  # noqa: F401
import procesador_mad  # noqa: F401
import generar_excel_profesional  # noqa: F401
import generar_pdf_profesional  # noqa: F401


def _puerto_disponible(puerto_inicial=8501):
    for puerto in range(puerto_inicial, puerto_inicial + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", puerto)) != 0:
                return puerto
    return puerto_inicial


def _abrir_navegador_cuando_liste(puerto):
    if os.environ.get("PRECIARIO_NO_BROWSER") == "1":
        return
    url = f"http://localhost:{puerto}"
    for _ in range(90):
        try:
            with socket.create_connection(("127.0.0.1", puerto), timeout=0.3):
                webbrowser.open(url)
                return
        except OSError:
            time.sleep(0.3)


def main():
    multiprocessing.freeze_support()

    base_dir = sys._MEIPASS if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
    app_path = os.path.join(base_dir, "app_preciario.py")

    # Evitar el prompt interactivo de email de Streamlit en equipos nuevos
    os.environ["HOME"] = base_dir
    os.environ["USERPROFILE"] = base_dir
    os.environ["STREAMLIT_GLOBAL_DEVELOPMENT_MODE"] = "false"
    os.environ["STREAMLIT_BROWSER_GATHER_USAGE_STATS"] = "false"
    os.environ["STREAMLIT_SERVER_HEADLESS"] = "true"

    cred_dir = os.path.join(base_dir, ".streamlit")
    cred_file = os.path.join(cred_dir, "credentials.toml")
    if not os.path.exists(cred_file):
        os.makedirs(cred_dir, exist_ok=True)
        with open(cred_file, "w", encoding="utf-8") as fp:
            fp.write('[general]\nemail = ""\n')

    import streamlit.web.cli as stcli

    puerto = _puerto_disponible(8501)
    print("=" * 56)
    print("  Simulador de Preciario de Mantenimientos Toyota")
    print("=" * 56)
    print(f"Iniciando aplicación en http://localhost:{puerto} ...")
    print("No cierres esta ventana mientras uses el simulador.")
    print("=" * 56)

    if os.path.exists(base_dir):
        os.chdir(base_dir)

    threading.Thread(target=_abrir_navegador_cuando_liste, args=(puerto,), daemon=True).start()

    sys.argv = [
        "streamlit",
        "run",
        app_path,
        "--global.developmentMode=false",
        f"--server.port={puerto}",
        "--server.headless=true",
        "--browser.gatherUsageStats=false",
    ]
    sys.exit(stcli.main())


if __name__ == "__main__":
    main()
