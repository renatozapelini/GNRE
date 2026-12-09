"""Posição da janela do navegador do robô sem CDP (Firefox).

O Chromium aceita --window-position; o Firefox do Playwright não, e também
não expõe CDP. Aqui a janela é localizada pelo PID — só as que descendem
deste processo, para nunca mexer no Firefox que o usuário esteja usando — e
movida pela API do Windows.
"""

from __future__ import annotations

import ctypes
import os
import time
from ctypes import wintypes

_user32 = ctypes.windll.user32
_kernel32 = ctypes.windll.kernel32

_TH32CS_SNAPPROCESS = 0x00000002
_SWP_NOSIZE = 0x0001
_SWP_NOZORDER = 0x0004
_SWP_NOACTIVATE = 0x0010
_SWP_SHOWWINDOW = 0x0040

OFFSCREEN = -32000
CLASSES = ("MozillaWindowClass", "Chrome_WidgetWin_1")


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


_kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
_kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
_kernel32.Process32FirstW.argtypes = [
    wintypes.HANDLE,
    ctypes.POINTER(_PROCESSENTRY32W),
]
_kernel32.Process32NextW.argtypes = [
    wintypes.HANDLE,
    ctypes.POINTER(_PROCESSENTRY32W),
]
_kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
_user32.SetWindowPos.argtypes = [
    wintypes.HWND,
    wintypes.HWND,
    ctypes.c_int,
    ctypes.c_int,
    ctypes.c_int,
    ctypes.c_int,
    wintypes.UINT,
]
_user32.SetWindowPos.restype = wintypes.BOOL


def _descendentes() -> set[int]:
    """PIDs dos processos-filho deste processo (navegador do robô)."""
    raiz = os.getpid()
    instantaneo = _kernel32.CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
    if not instantaneo or instantaneo == wintypes.HANDLE(-1).value:
        return set()
    pais: dict[int, int] = {}
    entrada = _PROCESSENTRY32W()
    entrada.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
    try:
        if _kernel32.Process32FirstW(instantaneo, ctypes.byref(entrada)):
            while True:
                pais[int(entrada.th32ProcessID)] = int(entrada.th32ParentProcessID)
                if not _kernel32.Process32NextW(instantaneo, ctypes.byref(entrada)):
                    break
    finally:
        _kernel32.CloseHandle(instantaneo)
    filhos: set[int] = set()
    mudou = True
    while mudou:
        mudou = False
        for pid, pai in pais.items():
            if pid in filhos or pid == raiz:
                continue
            if pai == raiz or pai in filhos:
                filhos.add(pid)
                mudou = True
    return filhos


def _janelas() -> list[int]:
    pids = _descendentes()
    if not pids:
        return []
    achadas: list[int] = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def visitar(hwnd, _parametro):
        pid = wintypes.DWORD()
        _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value in pids and _user32.IsWindowVisible(hwnd):
            buffer = ctypes.create_unicode_buffer(256)
            _user32.GetClassNameW(hwnd, buffer, 256)
            if buffer.value in CLASSES:
                achadas.append(hwnd)
        return True

    _user32.EnumWindows(visitar, 0)
    return achadas


def encontrar(espera: float = 8.0) -> int | None:
    """Primeira janela do navegador do robô (espera a janela ser criada)."""
    limite = time.monotonic() + espera
    while True:
        janelas = _janelas()
        if janelas:
            return janelas[0]
        if time.monotonic() >= limite:
            return None
        time.sleep(0.15)


def _mover(hwnd: int, x: int, y: int) -> None:
    _user32.SetWindowPos(
        hwnd, 0, int(x), int(y), 0, 0, _SWP_NOSIZE | _SWP_NOZORDER | _SWP_SHOWWINDOW
    )


def _retangulo(hwnd: int) -> tuple[int, int, int, int] | None:
    ret = wintypes.RECT()
    if _user32.GetWindowRect(hwnd, ctypes.byref(ret)):
        return ret.left, ret.top, ret.right - ret.left, ret.bottom - ret.top
    return None


def mover_para_fora(espera: float = 8.0) -> bool:
    """Joga a janela para fora da tela (visível, não minimizada)."""
    hwnd = encontrar(espera)
    if hwnd is None:
        return False
    _mover(hwnd, OFFSCREEN, OFFSCREEN)
    return True


def centralizar(espera: float = 3.0, trazer_frente: bool = True) -> bool:
    """Centraliza a janela em tamanho normal e traz para frente."""
    hwnd = encontrar(espera)
    if hwnd is None:
        return False
    tela = _user32.GetSystemMetrics(0) or 1366
    altura_tela = _user32.GetSystemMetrics(1) or 768
    atual = _retangulo(hwnd)
    largura, altura = (atual[2], atual[3]) if atual else (1200, 820)
    largura = min(largura, max(640, tela - 80))
    altura = min(altura, max(480, altura_tela - 80))
    esquerda = max(0, (tela - largura) // 2)
    topo = max(0, (altura_tela - altura) // 2)
    _user32.SetWindowPos(
        hwnd,
        0,
        esquerda,
        topo,
        largura,
        altura,
        _SWP_NOZORDER | _SWP_SHOWWINDOW,
    )
    if trazer_frente:
        _user32.SetForegroundWindow(hwnd)
    return True
