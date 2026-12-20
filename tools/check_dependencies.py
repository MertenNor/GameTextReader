"""Checks what a built GameTextReader needs from the Windows it runs on, to catch what
works here but wouldn't on a fresh Windows. Give it the folder the program's files are in
(a folder build, or the folder a single-file build unpacks itself to while it runs):

    python tools/check_dependencies.py <folder>

It reads every .dll, .pyd and .exe in the folder, collects the DLLs they ask Windows for,
and says which of those are neither in the folder nor part of a standard Windows. The ones
that matter most are Microsoft's Visual C++ runtime files (msvcp140.dll and its relatives):
they aren't part of Windows, so they must be packed with the program. Needs the pefile
library, which PyInstaller brings. No Qt/UI code here.

Exit code: 0 when nothing is missing, 1 when a Visual C++ runtime file isn't packed.
"""
import os
import sys

import pefile

# DLLs every Windows 10 and 11 has (part of the system itself). Anything else a program asks
# for has to come with the program or be listed for a person to judge.
BASE_WINDOWS = {
    "kernel32.dll", "kernelbase.dll", "ntdll.dll", "user32.dll", "gdi32.dll", "gdi32full.dll", "win32u.dll",
    "advapi32.dll", "sechost.dll", "shell32.dll", "shlwapi.dll", "shcore.dll", "ole32.dll", "oleaut32.dll",
    "combase.dll", "rpcrt4.dll", "ws2_32.dll", "wsock32.dll", "mswsock.dll", "dnsapi.dll", "iphlpapi.dll",
    "winhttp.dll", "wininet.dll", "urlmon.dll", "crypt32.dll", "bcrypt.dll", "bcryptprimitives.dll",
    "ncrypt.dll", "wintrust.dll", "secur32.dll", "sspicli.dll", "imm32.dll", "comctl32.dll", "comdlg32.dll",
    "version.dll", "winmm.dll", "uxtheme.dll", "dwmapi.dll", "setupapi.dll", "cfgmgr32.dll", "userenv.dll",
    "netapi32.dll", "psapi.dll", "powrprof.dll", "propsys.dll", "windowscodecs.dll", "oleacc.dll",
    "uiautomationcore.dll", "msctf.dll", "d3d9.dll", "d3d11.dll", "d3d12.dll", "dxgi.dll", "dwrite.dll",
    "d2d1.dll", "opengl32.dll", "glu32.dll", "hid.dll", "cabinet.dll", "msi.dll", "wldap32.dll", "mpr.dll",
    "normaliz.dll", "ucrtbase.dll", "msvcrt.dll", "dbghelp.dll", "dbgcore.dll", "wtsapi32.dll", "winspool.drv",
    "authz.dll", "shfolder.dll", "wevtapi.dll", "mscms.dll", "rstrtmgr.dll", "ntmarta.dll", "pdh.dll",
    "dxcore.dll", "dcomp.dll", "dwmcore.dll", "icu.dll", "bcp47langs.dll", "nlaapi.dll", "dhcpcsvc.dll",
    "winnsi.dll", "avrt.dll", "mmdevapi.dll", "audioses.dll", "d3dcompiler_47.dll", "msasn1.dll", "gdiplus.dll",
    "python3.dll",  # Python's own, which the program carries.
}
# Microsoft's Visual C++ runtime: not part of Windows, so it has to be packed with the program.
VC_PREFIXES = ("msvcp", "vcruntime", "concrt", "vcomp", "vccorlib")


def imported_dlls(path: str) -> set[str]:
    try:
        binary = pefile.PE(path, fast_load=True)
        binary.parse_data_directories(
            directories=[
                pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_IMPORT"],
                pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_DELAY_IMPORT"],
            ]
        )
    except (pefile.PEFormatError, OSError):
        return set()
    names = set()
    for entry in getattr(binary, "DIRECTORY_ENTRY_IMPORT", []) + getattr(binary, "DIRECTORY_ENTRY_DELAY_IMPORT", []):
        names.add(entry.dll.decode("ascii", "replace").lower())
    binary.close()
    return names


def main(folder: str) -> int:
    packed: set[str] = set()
    users: dict[str, set[str]] = {}
    binaries = []
    for root, _, names in os.walk(folder):
        for name in names:
            packed.add(name.lower())
            if name.lower().endswith((".dll", ".pyd", ".exe")):
                binaries.append(os.path.join(root, name))
    for path in binaries:
        for dll in imported_dlls(path):
            users.setdefault(dll, set()).add(os.path.basename(path))

    missing_vc, unknown = [], []
    for dll in sorted(users):
        if dll in packed or dll.startswith(("api-ms-win-", "ext-ms-win-")) or dll in BASE_WINDOWS:
            continue
        (missing_vc if dll.startswith(VC_PREFIXES) else unknown).append(dll)

    print(f"Looked at {len(binaries)} files; they ask for {len(users)} different DLLs.")
    print(f"Packed with the program: {sorted(name for name in packed if name.startswith(VC_PREFIXES))}")
    if unknown:
        print("\nAsked of Windows, but not packed and not on the standard list (check a clean Windows has them):")
        for dll in unknown:
            print(f"  {dll}   (asked by {', '.join(sorted(users[dll])[:3])})")
    if missing_vc:
        print("\nMISSING Visual C++ runtime files (a fresh Windows doesn't have these):")
        for dll in missing_vc:
            print(f"  {dll}   (asked by {', '.join(sorted(users[dll])[:3])})")
        return 1
    print("\nNo Visual C++ runtime file is missing." if not unknown else "\nNo Visual C++ runtime file is missing; the list above is for a person to judge.")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2 or not os.path.isdir(sys.argv[1]):
        print(__doc__)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
