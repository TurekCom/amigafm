"""Windows smoke test of the optional provider. Only a fresh regular image is mounted."""

import ctypes
import os
from pathlib import Path
import signal
import subprocess
import sys
import tempfile
import time
import uuid


def main(provider, mke2fs, e2tools):
    with tempfile.TemporaryDirectory(prefix="amigafm-winfsp-") as directory:
        root = Path(directory).resolve()
        disk = root / "test.img"
        with disk.open("xb") as f:
            f.truncate(64 << 20)
        seed = root / "seed"
        seed.mkdir()
        token = uuid.uuid4().hex
        (seed / "marker").write_text(token, encoding="ascii")
        subprocess.run([mke2fs, "-q", "-F", "-t", "ext4", "-b", "4096", "-d", seed, disk], check=True)
        fsck = [e2tools, "--unpin-program=e2fsck", "-fn", disk]
        subprocess.run(fsck, check=True)
        mount = root / "volume"
        if Path(provider).stem.lower() == "ext4windows":
            drives = ctypes.windll.kernel32.GetLogicalDrives()
            if not drives:
                raise OSError("cannot enumerate drive letters")
            letter = next(chr(65+n) for n in range(25, 4, -1) if not drives & (1 << n))
            mount = Path(letter + ":\\")
            args = [provider, disk, letter + ":", "--rw"]
        else:
            args = [provider, "mount", disk, "--drive", mount]
        occupants = (ctypes.c_uint32 * 1)()
        if not ctypes.windll.kernel32.GetConsoleProcessList(occupants, len(occupants)):
            kernel = ctypes.WinDLL("kernel32", use_last_error=True)
            if not kernel.AllocConsole() and ctypes.get_last_error() != 5:
                raise ctypes.WinError(ctypes.get_last_error())
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        with subprocess.Popen(args, creationflags=subprocess.CREATE_NEW_PROCESS_GROUP) as child:
            try:
                deadline = time.monotonic() + 15
                while True:
                    if child.poll() is not None:
                        raise RuntimeError(f"mount exited with {child.returncode}")
                    if (mount / "marker").is_file() and (mount / "marker").read_text(encoding="ascii") == token:
                        break
                    if time.monotonic() >= deadline:
                        raise TimeoutError("test volume did not appear")
                    time.sleep(0.1)
                if Path(provider).stem.lower() == "ext4windows":
                    fsname = ctypes.create_unicode_buffer(128)
                    if not ctypes.windll.kernel32.GetVolumeInformationW(str(mount), None, 0, None, None, None, fsname, len(fsname)):
                        raise ctypes.WinError()
                    print("Mounted Windows filesystem:", fsname.value, flush=True)
                    if fsname.value.casefold() not in ("ext4", "winfsp-ext4"):
                        raise RuntimeError("unrecognised Windows filesystem name")
                folder = mount / "folder"
                folder.mkdir()
                old = folder / "first"
                old.write_bytes(b"first version")
                new = folder / "second"
                old.rename(new)
                new.write_bytes(b"replacement")
                assert new.read_bytes() == b"replacement"
                new.rename(mount / "kept")
                (mount / "marker").unlink()
                folder.rmdir()
            finally:
                if child.poll() is None:
                    child.send_signal(signal.CTRL_BREAK_EVENT)
                    try:
                        child.wait(timeout=10)
                    except subprocess.TimeoutExpired:
                        child.kill()
                        child.wait()
                        raise
        subprocess.run(fsck, check=True)
        seven_zip = Path(os.environ["ProgramFiles"]) / "7-Zip" / "7z.exe"
        data = subprocess.check_output([seven_zip, "x", "-so", "-text", disk, "kept"])
        if data != b"replacement":
            raise RuntimeError(f"detached image did not retain the replacement: {data!r}")
        print("PASS: create, rename, replace, move, delete, detached readback and e2fsck")


if __name__ == "__main__":
    if os.name != "nt" or len(sys.argv) != 4:
        sys.exit("usage on Windows: test-ext4-provider.py ext4.exe mke2fs.exe e2fsprogs.exe")
    main(*(str(Path(p).resolve(strict=True)) for p in sys.argv[1:]))
