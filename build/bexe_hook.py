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



# Bexe : impose l'icône choisie à la fenêtre ET à la barre des tâches de Windows
def _bexe_force_icon():
    if sys.platform != "win32":
        return
    try:
        import ctypes
        import os
        import threading
        import time
        from ctypes import wintypes

        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.argv[0])))
        png = os.path.join(base, "fichiers", "icon.png")
        if not os.path.isfile(png):
            return  # aucune icône choisie dans Bexe
        with open(png, "rb") as handle:
            data = handle.read()

        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32

        # Identité propre à l'application : la barre des tâches ne la confond plus avec une autre
        try:
            stem = os.path.splitext(os.path.basename(sys.executable))[0]
            shell32.SetCurrentProcessExplicitAppUserModelID(ctypes.c_wchar_p("Bexe." + stem))
        except Exception:
            pass

        user32.CreateIconFromResourceEx.argtypes = [ctypes.c_char_p, wintypes.DWORD, wintypes.BOOL,
                                                    wintypes.DWORD, ctypes.c_int, ctypes.c_int, wintypes.UINT]
        user32.CreateIconFromResourceEx.restype = ctypes.c_void_p
        user32.PrivateExtractIconsW.argtypes = [ctypes.c_wchar_p, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                                ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(wintypes.UINT),
                                                wintypes.UINT, wintypes.UINT]
        user32.PrivateExtractIconsW.restype = wintypes.UINT
        user32.GetSystemMetrics.argtypes = [ctypes.c_int]
        user32.GetSystemMetrics.restype = ctypes.c_int
        user32.EnumWindows.argtypes = [ctypes.c_void_p, wintypes.LPARAM]
        user32.EnumWindows.restype = wintypes.BOOL
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.IsWindowVisible.argtypes = [wintypes.HWND]
        user32.IsWindowVisible.restype = wintypes.BOOL
        user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
        user32.GetWindow.restype = ctypes.c_void_p
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.SendMessageW.restype = ctypes.c_ssize_t

        def make_icon(size):
            # 1) l'image choisie dans Bexe, 2) à défaut l'icône de l'EXE
            handle = user32.CreateIconFromResourceEx(data, len(data), True, 0x00030000, size, size, 0)
            if handle:
                return handle
            icon = ctypes.c_void_p()
            ident = wintypes.UINT()
            count = user32.PrivateExtractIconsW(sys.executable, 0, size, size,
                                                ctypes.byref(icon), ctypes.byref(ident), 1, 0)
            return icon.value if count not in (0, 0xFFFFFFFF) else None

        small = make_icon(user32.GetSystemMetrics(49) or 16)       # SM_CXSMICON : barre de titre
        big = make_icon(min(128, (user32.GetSystemMetrics(11) or 32) * 2))  # SM_CXICON : barre des tâches
        if not small or not big:
            return

        found = []
        enum_type = getattr(ctypes, "WINFUNCTYPE", ctypes.CFUNCTYPE)

        def collect(hwnd, lparam):
            pid = wintypes.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            # fenêtre visible de ce programme, sans propriétaire (pas une boîte de dialogue)
            if pid.value == os.getpid() and user32.IsWindowVisible(hwnd) and not user32.GetWindow(hwnd, 4):
                found.append(hwnd)
            return True

        callback = enum_type(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)(collect)

        def worker():
            while True:
                try:
                    del found[:]
                    user32.EnumWindows(callback, 0)
                    for hwnd in list(found):
                        if user32.SendMessageW(hwnd, 0x007F, 1, 0) != big:   # WM_GETICON, ICON_BIG
                            user32.SendMessageW(hwnd, 0x0080, 0, small)      # WM_SETICON, ICON_SMALL
                            user32.SendMessageW(hwnd, 0x0080, 1, big)        # WM_SETICON, ICON_BIG
                except Exception:
                    pass
                time.sleep(1)

        threading.Thread(target=worker, daemon=True).start()
    except Exception:
        pass


_bexe_force_icon()
