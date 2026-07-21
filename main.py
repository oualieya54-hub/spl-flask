"""
Point d'entree de l'application desktop.
Lance le serveur Flask en arriere-plan puis ouvre une fenetre native
(pywebview) qui l'affiche - comme une vraie application, sans navigateur.
"""
import threading
import webview

from app import app as flask_app


def run_server():
    flask_app.run(host='127.0.0.1', port=5678, debug=False, use_reloader=False)


if __name__ == '__main__':
    t = threading.Thread(target=run_server, daemon=True)
    t.start()

    webview.create_window(
        'SPL Suivi Fournisseurs',
        'http://127.0.0.1:5678',
        width=1280,
        height=860,
        min_size=(900, 600),
        background_color='#0B0F14',
    )
    webview.start()
