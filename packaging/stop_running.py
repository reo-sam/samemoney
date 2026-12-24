# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
# The installer runs this with the Python of the SameMoney that is already installed, before it replaces the files: a copy
# without a window may still be running, and Windows can't replace files in use. First the copy is asked to quit, which waits
# until it has finished what it is doing. Whatever still runs from this folder after that is ended.
# It becomes part of a command line: no double quotes, no square brackets, no percent signs, and nothing newer than SameMoney 0.1.
import ctypes, json, os, pathlib, sys, time, urllib.request as u
from ctypes import wintypes as w
k = ctypes.WinDLL('kernel32')
k.OpenProcess.restype = w.HANDLE
k.OpenProcess.argtypes = (w.DWORD, w.BOOL, w.DWORD)
k.QueryFullProcessImageNameW.argtypes = (w.HANDLE, w.DWORD, w.LPWSTR, ctypes.POINTER(w.DWORD))
k.TerminateProcess.argtypes = (w.HANDLE, w.UINT)
k.WaitForSingleObject.argtypes = (w.HANDLE, w.DWORD)
k.CloseHandle.argtypes = (w.HANDLE,)
here = os.path.dirname(sys.executable).lower()


def running(end):
    ids, got, n = (w.DWORD * 8192)(), w.DWORD(), 0
    k.K32EnumProcesses(ids, ctypes.sizeof(ids), ctypes.byref(got))
    for pid in tuple(ids).__iter__():
        h = k.OpenProcess(0x101001, False, pid) if pid and pid != os.getpid() else None
        if not h:
            continue
        name, size = ctypes.create_unicode_buffer(1024), w.DWORD(1024)
        if k.QueryFullProcessImageNameW(h, 0, name, ctypes.byref(size)) and os.path.dirname(name.value).lower() == here:
            n += 1
            if end:
                k.TerminateProcess(h, 1)
                k.WaitForSingleObject(h, 5000)
        k.CloseHandle(h)
    return n


if running(False):
    try:
        key = json.loads((pathlib.Path.home() / 'samemoney-data' / 'app_settings.json').read_text(encoding='utf-8')).get('key')
        web = u.build_opener(u.ProxyHandler({}))
        for port in range(8770, 8780):
            if not running(False):
                break
            try:
                cookie = 'mfkey=' + key + '; samemoney_' + str(port) + '=' + key
                web.open(u.Request('http://127.0.0.1:' + str(port) + '/api/quit', data=b'{}', headers={'X-MF': '1', 'Cookie': cookie}), timeout=20).read()
            except Exception:
                pass
        for i in range(20):
            if not running(False):
                break
            time.sleep(0.25)
    except Exception:
        pass
    running(True)
