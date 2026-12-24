# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""Builds the Windows installer, on Linux:

    apt install wixl
    micromamba create -p winpy --platform win-64 -c conda-forge python=3.13
    uv run --no-project --python 3.13 --with pillow packaging/build_msi.py winpy dist

The MSI carries its own Python and libraries, so nothing else has to be installed. It installs for the current user only, under
%LOCALAPPDATA%\\Programs, and never asks for an administrator. Your data is not inside that folder, so upgrading or removing
the app leaves it alone.

This script must run under the same Python minor version as the one it packs, because it compiles the modules.
"""
import compileall
import hashlib
import io
import json
import py_compile
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr as q

ROOT = Path(__file__).resolve().parent.parent
PRODUCT = "SameMoney"
PACKAGE = "samemoney"
MAKER = "reo-sam"
UPGRADE = "1817A38B-D82A-4DE0-BC7C-DDBE9776A8D2"  # never change: this is how a new version finds the old one
UNCHECKED = py_compile.PycInvalidationMode.UNCHECKED_HASH
# conda-forge keeps these in Library\bin; next to python.exe they are found without a PATH
DLLS = ("libssl-3-x64.dll", "libcrypto-3-x64.dll", "sqlite3.dll", "libexpat.dll", "liblzma.dll", "libbz2.dll", "zlib.dll", "ffi-8.dll",
        "ffi.dll", "libffi-8.dll", "bz2.dll", "expat.dll", "libmpdec-4.dll", "zstd.dll", "libzstd.dll")
DROP_LIB = {"test", "tests", "idlelib", "ensurepip", "tkinter", "turtledemo", "lib2to3", "site-packages", "__pycache__", "venv"}
DROP_PYD = re.compile(r"^(_test.*|_ctypes_test|_tkinter|xxlimited.*)\.pyd$")


def icon(path):
    from PIL import Image, ImageDraw
    big = Image.new("RGBA", (1024, 1024), (0, 0, 0, 0))
    d = ImageDraw.Draw(big)
    d.rounded_rectangle((32, 32, 992, 992), 200, fill="#1a1a1a")
    d.line([(180, 780), (430, 660), (620, 610), (850, 440)], fill="#f3722c", width=74, joint="curve")
    d.line([(180, 780), (430, 580), (620, 480), (850, 230)], fill="#5aa2f5", width=74, joint="curve")
    for x, y, c in ((180, 780, "#ffffff"), (850, 440, "#f3722c"), (850, 230, "#5aa2f5")):
        d.ellipse((x - 58, y - 58, x + 58, y + 58), fill=c)
    big.resize((256, 256), Image.LANCZOS).save(path, sizes=[(s, s) for s in (16, 24, 32, 48, 64, 128, 256)])


def payload(winpy, out):
    """Python the way python.org's embeddable package lays it out: standard library in one zip, search path in a ._pth file."""
    out.mkdir(parents=True)
    dll = next(p for p in winpy.glob("python3??.dll"))
    if dll.stem != f"python{sys.version_info[0]}{sys.version_info[1]}":
        sys.exit(f"Run this with the same Python version as {dll.name}.")
    for f in [winpy / "python.exe", winpy / "pythonw.exe", dll, winpy / "python3.dll", winpy / "LICENSE_PYTHON.txt", *winpy.glob("vcruntime140*.dll"),
              winpy / "msvcp140.dll", *(winpy / "Library" / "bin" / n for n in DLLS)]:
        if f.exists() and not f.name.endswith("_threads.dll"):
            shutil.copy(f, out / f.name)
    if (winpy / "zlib.dll").exists():
        shutil.copy(winpy / "zlib.dll", out)
    for f in (winpy / "DLLs").glob("*.pyd"):
        if not DROP_PYD.match(f.name):
            shutil.copy(f, out / f.name)
    with zipfile.ZipFile(out / f"{dll.stem}.zip", "w", zipfile.ZIP_DEFLATED) as z:
        lib = winpy / "Lib"
        for f in sorted(lib.rglob("*.py")):
            rel = f.relative_to(lib)
            if DROP_LIB & set(rel.parts[:-1]) or rel.parts[0].startswith("config-"):
                continue
            tmp = out / "tmp.pyc"
            py_compile.compile(str(f), str(tmp), dfile=rel.as_posix(), doraise=True, invalidation_mode=UNCHECKED)
            z.write(tmp, rel.with_suffix(".pyc").as_posix())
            tmp.unlink()
    (out / f"{dll.stem}._pth").write_text(f"{dll.stem}.zip\n.\nsite-packages\n")

    site, req = out / "site-packages", out / "requirements.txt"
    subprocess.run(["uv", "export", "--frozen", "--no-dev", "--no-emit-project", "-q", "-o", str(req)], cwd=ROOT, check=True)
    subprocess.run(["uv", "pip", "install", "-q", "--require-hashes", "--only-binary", ":all:", "--python-platform", "x86_64-pc-windows-msvc",
                    "--python-version", f"{sys.version_info[0]}.{sys.version_info[1]}", "--target", str(site), "-r", str(req)], check=True)
    req.unlink()
    shutil.rmtree(site / "bin", ignore_errors=True)
    (site / ".lock").unlink(missing_ok=True)
    shutil.copytree(ROOT / PACKAGE, site / PACKAGE, ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copy(ROOT / "docs" / "MANUAL.md", site / PACKAGE)
    shutil.copy(ROOT / "LICENSE", out)
    for meta in (winpy / "conda-meta").glob("*.json"):  # licences of the DLLs; the Python packages carry their own
        m = json.loads(meta.read_text())
        src = Path(m.get("extracted_package_dir", "")) / "info" / "licenses"
        if src.is_dir() and m["name"] in ("openssl", "libsqlite", "libexpat", "libffi", "liblzma", "bzip2", "libbz2", "libzlib", "libmpdec"):
            shutil.copytree(src, out / "licenses" / m["name"])
    compileall.compile_dir(site, quiet=2, stripdir=str(site), invalidation_mode=UNCHECKED)
    # The Start menu entry has no window (pythonw.exe). This one has, for finding out why something doesn't work.
    (out / "start with window.cmd").write_bytes(f"""@echo off
title {PRODUCT} - keep this window open while you use the page
"%~dp0python.exe" -B -m {PACKAGE} %*
echo.
pause
""".replace("\n", "\r\n").encode())
    icon(out / "app.ico")


def stop_running():
    """packaging/stop_running.py as one argument for "pythonw.exe -c". In an MSI, [x] and {x} stand for properties, so braces go too."""
    code = "\n".join(x for x in (ROOT / "packaging" / "stop_running.py").read_text(encoding="utf-8").splitlines()
                     if x.strip() and not x.startswith("#"))
    compile(code, "stop_running.py", "exec")
    line = "exec(" + repr(code.replace("{}", "dict()")).replace("{", "\\x7b").replace("}", "\\x7d") + ")"
    if line[5] == '"':  # repr chose double quotes because the code holds single ones
        line = "exec('" + line[6:-2].replace("'", "\\x27") + "')"
    if set('"[]{}%') & set(line) or eval(line[5:-1]) != code.replace("{}", "dict()"):
        sys.exit("packaging/stop_running.py can't be put on a command line")
    return line


def wxs(folder, version):
    """One component per file. Ids come from the path, so they stay the same from one version to the next."""
    comps, n = [], 0

    def ident(p):
        return "f" + hashlib.sha1(p.encode()).hexdigest()[:20]

    def walk(d, depth):
        nonlocal n
        pad, body = "  " * depth, io.StringIO()
        for f in sorted(x for x in d.iterdir() if x.is_file()):
            rel = f.relative_to(folder).as_posix()
            i = ident(rel)
            guid = str(uuid.uuid5(uuid.UUID(UPGRADE), rel)).upper()
            comps.append(i)
            n += 1
            body.write(f'{pad}<Component Id="{i}" Guid="{guid}" Win64="yes"><File Id="{i}" KeyPath="yes" Name={q(f.name)} '
                       f'Source={q(str(f))}/></Component>\n')
        for s in sorted(x for x in d.iterdir() if x.is_dir()):
            body.write(f'{pad}<Directory Id="{ident(s.relative_to(folder).as_posix() + "/")}" Name={q(s.name)}>\n{walk(s, depth + 1)}{pad}</Directory>\n')
        return body.getvalue()

    files = walk(folder, 5)
    return f"""<?xml version="1.0" encoding="utf-8"?>
<Wix xmlns="http://schemas.microsoft.com/wix/2006/wi">
  <Product Id="*" Name="{PRODUCT}" Language="1033" Version="{version}" Manufacturer="{MAKER}" UpgradeCode="{UPGRADE}">
    <Package InstallerVersion="500" Compressed="yes" InstallScope="perUser"
             Description="{PRODUCT} {version}" Manufacturer="{MAKER}"/>
    <MajorUpgrade DowngradeErrorMessage="A newer version of {PRODUCT} is already installed."/>
    <Media Id="1" Cabinet="app.cab" EmbedCab="yes"/>
    <Icon Id="app.ico" SourceFile={q(str(folder / "app.ico"))}/>
    <Property Id="ARPPRODUCTICON" Value="app.ico"/>
    <Property Id="ARPNOMODIFY" Value="1"/>
    <!-- Copy every file, always. Windows otherwise skips files whose version hasn't changed, such as python.exe, just before it
         removes the older SameMoney together with them. -->
    <Property Id="REINSTALLMODE" Value="amus"/>
    <!-- A running copy would keep its files in use. End it before Windows looks for that. Nothing happens if none is installed. -->
    <CustomAction Id="FindPython" Property="INSTALLEDPYTHON" Value="[INSTALLDIR]pythonw.exe"/>
    <CustomAction Id="StopRunning" Property="INSTALLEDPYTHON" ExeCommand={q('-B -c "' + stop_running() + '"')} Execute="immediate" Return="ignore"/>
    <InstallExecuteSequence>
      <Custom Action="FindPython" After="CostFinalize">WIX_UPGRADE_DETECTED OR REMOVE="ALL"</Custom>
      <Custom Action="StopRunning" After="FindPython">WIX_UPGRADE_DETECTED OR REMOVE="ALL"</Custom>
    </InstallExecuteSequence>
    <Directory Id="TARGETDIR" Name="SourceDir">
      <Directory Id="LocalAppDataFolder">
        <Directory Id="Programs" Name="Programs">
          <Directory Id="INSTALLDIR" Name="{PRODUCT}">
{files}          </Directory>
        </Directory>
      </Directory>
      <Directory Id="ProgramMenuFolder">
        <Component Id="shortcuts" Guid="{str(uuid.uuid5(uuid.UUID(UPGRADE), 'shortcuts')).upper()}" Win64="yes">
          <Shortcut Id="sApp" Name="{PRODUCT}" Target="[INSTALLDIR]pythonw.exe" Arguments="-B -m {PACKAGE} --hidden"
                    WorkingDirectory="INSTALLDIR" Icon="app.ico" Description="Your mutual funds and shares, on a page only you can open"/>
          <Shortcut Id="sDemo" Name="{PRODUCT} (demo)" Target="[INSTALLDIR]pythonw.exe" Arguments="-B -m {PACKAGE} --hidden --demo"
                    WorkingDirectory="INSTALLDIR" Icon="app.ico" Description="The same page with invented data"/>
          <RegistryValue Root="HKCU" Key="Software\\{PRODUCT}" Name="installed" Type="integer" Value="1" KeyPath="yes"/>
        </Component>
      </Directory>
    </Directory>
    <Feature Id="Main" Level="1">
      <ComponentRef Id="shortcuts"/>
{chr(10).join(f'      <ComponentRef Id="{c}"/>' for c in comps)}
    </Feature>
  </Product>
</Wix>
""", n


def main():
    winpy, dist = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()
    version = re.search(r'__version__ = "([\d.]+)"', (ROOT / PACKAGE / "__init__.py").read_text())[1]
    work = dist / "msi"
    shutil.rmtree(work, ignore_errors=True)
    payload(winpy, work / "app")
    text, n = wxs(work / "app", version)
    (work / "app.wxs").write_text(text, encoding="utf-8")
    out = dist / f"{PRODUCT.replace(' ', '-')}-{version}.msi"
    subprocess.run(["wixl", "-a", "x64", "-o", str(out), str(work / "app.wxs")], check=True)
    size = sum(f.stat().st_size for f in (work / "app").rglob("*") if f.is_file())
    print(f"{out}  {out.stat().st_size / 1e6:.1f} MB, {n} files, {size / 1e6:.0f} MB installed")


if __name__ == "__main__":
    main()
