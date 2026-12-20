# Bexe : vérifie que WebView2 est installé avant de lancer l'application
import sys


def _bexe_webview2_present():
    import winreg
    guid = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    paths = [
        "SOFTWARE\\WOW6432Node\\Microsoft\\EdgeUpdate\\Clients\\" + guid,
        "SOFTWARE\\Microsoft\\EdgeUpdate\\Clients\\" + guid,
    ]
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for path in paths:
            for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
                try:
                    with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as key:
                        version = winreg.QueryValueEx(key, "pv")[0]
                        if version and version != "0.0.0.0":
                            return True
                except OSError:
                    pass
    return False


def _bexe_check_webview2():
    if sys.platform != "win32":
        return
    try:
        if _bexe_webview2_present():
            return
        import ctypes
        import webbrowser
        text = ("Cette application a besoin de Microsoft Edge WebView2, qui semble absent de ce PC.\n\n"
                "Oui : ouvrir la page de téléchargement (installe-le puis relance l'application).\n"
                "Non : essayer quand même.")
        if ctypes.windll.user32.MessageBoxW(0, text, "WebView2 manquant", 0x34) == 6:
            webbrowser.open("https://go.microsoft.com/fwlink/p/?LinkId=2124703")
            sys.exit(0)
    except Exception:
        pass


_bexe_check_webview2()
