"""Debugger guard for a hidden automation Word started by the build or the test harness.

Why (see .superpowers/sdd/2026-10-11-skripsikit-core/harness-crash-report-2.md):
* VBE7 (64-bit VBA) writes small native call thunks into ordinary heap blocks and VirtualProtects
  them to PAGE_EXECUTE_READWRITE, which changes the whole 4 KB heap page shared with other heap
  data. On this machine such a page intermittently drops back to PAGE_READWRITE while the thunk
  is still live (content unchanged), and the next VBA call through it dies with a DEP fault
  (0xc0000005, ExceptionInformation[0] == 8, faulting module "unknown"). All 10 crash dumps from
  2026-10-11 show exactly that; it is timing dependent (an Office/Windows race, not our VBA).
* A crashed automation Word is restarted by Windows Error Reporting as a VISIBLE
  `WINWORD.EXE /restore` (Word registers that restart command line even when automated), which
  then opens "Recovered" documents.

Attaching as a debugger fixes both, for the guarded process only:
* a first-chance DEP fault whose target is a VBE7 thunk in a private, committed, non-executable
  page is repaired (page made executable again) and execution continues;
* any other unhandled (second-chance) exception terminates the process: the debugger sees it
  before WER, so there is no restart, no dump and no recovery prompt;
* kill-on-exit: if the Python process dies, Windows kills the guarded Word with it, so no orphan
  automation Word survives a killed harness.
Nothing global is changed. Only a process this Python started is ever attached.
"""
from __future__ import annotations

import ctypes
import os
import threading
import time
from ctypes import wintypes

k32 = ctypes.WinDLL("kernel32", use_last_error=True)

DEBUG_EVENT_EXCEPTION = 1
CREATE_PROCESS_DEBUG_EVENT = 3
EXIT_THREAD_DEBUG_EVENT = 4
EXIT_PROCESS_DEBUG_EVENT = 5
LOAD_DLL_DEBUG_EVENT = 6
DBG_CONTINUE = 0x00010002
DBG_EXCEPTION_NOT_HANDLED = 0x80010001
STATUS_BREAKPOINT = 0x80000003
STATUS_ACCESS_VIOLATION = 0xC0000005
MEM_COMMIT = 0x1000
MEM_PRIVATE = 0x20000
EXEC_PROTECT = {0x10, 0x20, 0x40, 0x80}
PAGE_EXECUTE_READWRITE = 0x40
PROCESS_ALL_NEEDED = 0x0001 | 0x0008 | 0x0010 | 0x0020 | 0x0400 | 0x00100000
THUNK_PROLOGUE = bytes.fromhex("55488bec")  # push rbp; mov rbp, rsp  (VBE7 call thunk)
THUNK_MAX = 0x80                             # VBE7 thunks are 0x3c..0x80 bytes (harness-crash-report-2)


def thunk_start(buf: bytes, base: int, addr: int) -> int | None:
    """Start of the VBE7 thunk that holds addr (pure): buf is memory read from base (base <= addr); the last
    thunk prologue that starts at or before addr and less than THUNK_MAX bytes before it, else None."""
    off = addr - base
    if off < 0:
        return None
    i = buf.rfind(THUNK_PROLOGUE, 0, off + len(THUNK_PROLOGUE))
    if i < 0 or off - i >= THUNK_MAX:
        return None
    return base + i


def thunk_pages(start: int, addr: int) -> list[int]:
    """The pages to repair (pure): the thunk's own page and the faulting one (the same page, or the next one
    when the thunk ran on into it: 2026-11-23 17:22:24, a thunk at ...efe4 repaired, then the instruction
    at ...effc ran into the non-executable page ...f000 and Word died). No page the thunk has not reached."""
    return sorted({start & ~0xFFF, addr & ~0xFFF})


def fault_probe(addr: int, rip: int) -> int | None:
    """Where to look for the thunk (pure; bex re-review N2): the fault address itself when the faulting
    instruction starts there (rip == addr, or rip unknown); rip when an instruction that starts 1..15 bytes
    before a page boundary runs into the next page (addr page-aligned); None for anything else."""
    if not rip or rip == addr:
        return addr
    if addr & 0xFFF == 0 and 0 < addr - rip < 16:
        return rip
    return None


class EXCEPTION_RECORD(ctypes.Structure):
    _fields_ = [("ExceptionCode", wintypes.DWORD), ("ExceptionFlags", wintypes.DWORD),
                ("ExceptionRecord", ctypes.c_void_p), ("ExceptionAddress", ctypes.c_void_p),
                ("NumberParameters", wintypes.DWORD),
                ("ExceptionInformation", ctypes.c_uint64 * 15)]


class EXCEPTION_DEBUG_INFO(ctypes.Structure):
    _fields_ = [("ExceptionRecord", EXCEPTION_RECORD), ("dwFirstChance", wintypes.DWORD)]


class CREATE_PROCESS_DEBUG_INFO(ctypes.Structure):
    _fields_ = [("hFile", wintypes.HANDLE), ("hProcess", wintypes.HANDLE), ("hThread", wintypes.HANDLE),
                ("lpBaseOfImage", ctypes.c_void_p), ("dwDebugInfoFileOffset", wintypes.DWORD),
                ("nDebugInfoSize", wintypes.DWORD), ("lpThreadLocalBase", ctypes.c_void_p),
                ("lpStartAddress", ctypes.c_void_p), ("lpImageName", ctypes.c_void_p),
                ("fUnicode", wintypes.WORD)]


class LOAD_DLL_DEBUG_INFO(ctypes.Structure):
    _fields_ = [("hFile", wintypes.HANDLE), ("lpBaseOfDll", ctypes.c_void_p),
                ("dwDebugInfoFileOffset", wintypes.DWORD), ("nDebugInfoSize", wintypes.DWORD),
                ("lpImageName", ctypes.c_void_p), ("fUnicode", wintypes.WORD)]


class _U(ctypes.Union):
    _fields_ = [("Exception", EXCEPTION_DEBUG_INFO), ("CreateProcessInfo", CREATE_PROCESS_DEBUG_INFO),
                ("LoadDll", LOAD_DLL_DEBUG_INFO), ("raw", ctypes.c_byte * 160)]


class DEBUG_EVENT(ctypes.Structure):
    _fields_ = [("dwDebugEventCode", wintypes.DWORD), ("dwProcessId", wintypes.DWORD),
                ("dwThreadId", wintypes.DWORD), ("u", _U)]


class MBI(ctypes.Structure):
    _fields_ = [("BaseAddress", ctypes.c_void_p), ("AllocationBase", ctypes.c_void_p),
                ("AllocationProtect", wintypes.DWORD), ("PartitionId", wintypes.WORD),
                ("RegionSize", ctypes.c_size_t), ("State", wintypes.DWORD), ("Protect", wintypes.DWORD),
                ("Type", wintypes.DWORD)]


k32.OpenProcess.restype = wintypes.HANDLE
k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
k32.WaitForDebugEvent.argtypes = [ctypes.POINTER(DEBUG_EVENT), wintypes.DWORD]
k32.ContinueDebugEvent.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.DWORD]
k32.VirtualQueryEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.POINTER(MBI), ctypes.c_size_t]
k32.VirtualQueryEx.restype = ctypes.c_size_t
k32.VirtualProtectEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD,
                                 ctypes.POINTER(wintypes.DWORD)]
k32.ReadProcessMemory.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t,
                                  ctypes.POINTER(ctypes.c_size_t)]
k32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
k32.CloseHandle.argtypes = [wintypes.HANDLE]
k32.FlushInstructionCache.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t]
k32.OpenThread.restype = wintypes.HANDLE
k32.OpenThread.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
k32.GetThreadContext.argtypes = [wintypes.HANDLE, ctypes.c_void_p]

_psapi = ctypes.WinDLL("psapi", use_last_error=True)
_psapi.EnumProcessModulesEx.argtypes = [wintypes.HANDLE, ctypes.POINTER(ctypes.c_void_p), wintypes.DWORD,
                                        ctypes.POINTER(wintypes.DWORD), wintypes.DWORD]
_psapi.GetModuleBaseNameW.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.LPWSTR, wintypes.DWORD]


class _MODINFO(ctypes.Structure):
    _fields_ = [("base", ctypes.c_void_p), ("size", wintypes.DWORD), ("entry", ctypes.c_void_p)]


_psapi.GetModuleInformation.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.POINTER(_MODINFO), wintypes.DWORD]


def module_of(modules, addr: int) -> str:
    """'NAME+0xoff' for an address inside one of modules [(base, size, name)], else the bare hex address."""
    for base, size, name in modules:
        if base <= addr < base + size:
            return f"{name}+{addr - base:#x}"
    return f"{addr:#x}"


def return_slot(rip: int, rsp: int, rbp: int, start: int | None) -> tuple[int | None, str]:
    """Where the faulting thunk's return address is (pure; bex re-review N1). The VBE7 thunk starts with
    push rbp (1 byte) and mov rbp, rsp (3 bytes):
    - no thunk known, or the fault at its first byte: nothing pushed yet, [RSP];
    - after push rbp (rip = start + 1): [RSP+8];
    - after mov rbp, rsp (rip >= start + 4): [RBP+8];
    - anything else (rip before start, or inside the first two instructions): unreliable, (None, ...)."""
    if start is None:
        return rsp, "[RSP]"
    off = rip - start
    if off == 0:
        return rsp, "[RSP]"
    if off == 1:
        return rsp + 8, "[RSP+8]"
    if 4 <= off < THUNK_MAX:
        return rbp + 8, "[RBP+8]"
    return None, "unreliable"


def caller_text(modules, slot_value: int | None, how: str) -> str:
    """'module+off' of the return address (pure), with the slot named when it is not [RSP]."""
    if slot_value is None:
        return f"unreliable ({how})" if how != "unreliable" else "unreliable (mid-thunk)"
    name = module_of(modules, slot_value)
    return name if how == "[RSP]" else f"{name} (via {how})"


def caller_of(h, tid: int, start: int | None = None) -> str:
    """Who called the faulting thunk (start: its first byte, None when unknown), as module+offset from the
    return address slot (return_slot): VBE7.DLL = VBA calling native code through the thunk; USER32/COMCTL32
    = a Windows callback (AddressOf: hook, task dialog); OLEAUT32/WWLIB = an entry into VBA (Application.Run,
    an event). Diagnostics only; "" when it cannot be read."""
    try:
        raw = ctypes.create_string_buffer(1232 + 16)                     # AMD64 CONTEXT, 16-byte aligned
        base = (ctypes.addressof(raw) + 15) & ~15
        ctypes.c_uint32.from_address(base + 0x30).value = 0x100003         # CONTEXT_CONTROL | CONTEXT_INTEGER
        th = k32.OpenThread(0x0008 | 0x0040, False, tid)                   # GET_CONTEXT | QUERY_INFORMATION
        if not th:
            return ""
        try:
            if not k32.GetThreadContext(th, ctypes.c_void_p(base)):
                return ""
            rsp = ctypes.c_uint64.from_address(base + 0x98).value
            rbp = ctypes.c_uint64.from_address(base + 0xA0).value
            rip = ctypes.c_uint64.from_address(base + 0xF8).value
        finally:
            k32.CloseHandle(th)
        slot, how = return_slot(rip, rsp, rbp, start)
        if slot is None:
            return caller_text([], None, how)
        ret = ctypes.c_uint64()
        n = ctypes.c_size_t()
        if not k32.ReadProcessMemory(h, ctypes.c_void_p(slot), ctypes.byref(ret), 8, ctypes.byref(n)):
            return ""
        arr = (ctypes.c_void_p * 1024)()
        need = wintypes.DWORD()
        mods = []
        if _psapi.EnumProcessModulesEx(h, arr, ctypes.sizeof(arr), ctypes.byref(need), 3):
            for i in range(min(need.value // ctypes.sizeof(ctypes.c_void_p), 1024)):
                mi = _MODINFO()
                name = ctypes.create_unicode_buffer(260)
                _psapi.GetModuleBaseNameW(h, arr[i], name, 260)
                if _psapi.GetModuleInformation(h, arr[i], ctypes.byref(mi), ctypes.sizeof(mi)):
                    mods.append((mi.base or 0, mi.size, name.value))
        return caller_text(mods, ret.value, how)
    except Exception:  # noqa: BLE001 - diagnostics must never break the guard
        return ""


class CrashGuard:
    """Attach to one automation Word pid. `repairs` lists repaired DEP faults, `crash` holds the
    description of a fatal exception (the process was then terminated)."""

    def __init__(self, pid: int, log=None):
        self.pid = pid
        self.log = log or (lambda msg: None)
        self.repairs: list[str] = []
        self.crash: str | None = None
        self.attached = threading.Event()
        self.attach_error: int | None = None
        self.exited = threading.Event()
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._initial_bp_seen = False
        self.events: dict[str, int] = {}
        self.unrepaired_dep: dict[int, str] = {}   # thread id -> caller of a DEP fault not repaired (first chance)
        self.poll_ms = 100

    # ---- lifecycle ---------------------------------------------------------------
    def start(self, timeout: float = 15.0) -> "CrashGuard":
        self._thread = threading.Thread(target=self._run, name=f"crashguard-{self.pid}", daemon=True)
        self._thread.start()
        if not self.attached.wait(timeout):
            raise RuntimeError(f"crashguard: attach to {self.pid} timed out")
        if self.attach_error is not None:
            raise RuntimeError(f"crashguard: DebugActiveProcess({self.pid}) failed, error {self.attach_error}")
        return self

    def alive(self) -> bool:
        """The debug loop still runs and Word has not exited: a guard that died silently shows here."""
        return self._thread is not None and self._thread.is_alive() and not self.exited.is_set()

    def stop(self, timeout: float = 15.0) -> None:
        """Detach (if Word is still alive) and end the debug thread."""
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout)
        if os.environ.get("SK_CRASHGUARD_STATS"):
            self.log(f"crashguard: pid {self.pid} debug events {sorted(self.events.items())}")

    # ---- debug loop (must run on the attaching thread) -------------------------------
    def _run(self) -> None:
        if not k32.DebugActiveProcess(self.pid):
            self.attach_error = ctypes.get_last_error()
            self.attached.set()
            return
        k32.DebugSetProcessKillOnExit(True)
        self._h = k32.OpenProcess(PROCESS_ALL_NEEDED, False, self.pid)
        self.attached.set()
        ev = DEBUG_EVENT()
        try:
            while True:
                if self._stop.is_set():
                    k32.DebugActiveProcessStop(self.pid)
                    return
                if not k32.WaitForDebugEvent(ctypes.byref(ev), self.poll_ms):
                    self._idle()
                    continue
                try:
                    status = self._handle(ev)
                except Exception as exc:  # noqa: BLE001 - never leave Word frozen in a debug event
                    self.log(f"crashguard: internal error {exc!r}")
                    status = DBG_EXCEPTION_NOT_HANDLED if ev.dwDebugEventCode == DEBUG_EVENT_EXCEPTION \
                        else DBG_CONTINUE
                k32.ContinueDebugEvent(ev.dwProcessId, ev.dwThreadId, status)
                if ev.dwDebugEventCode == EXIT_PROCESS_DEBUG_EVENT:
                    self.exited.set()
                    return
        finally:
            if self._h:
                k32.CloseHandle(self._h)

    def _idle(self) -> None:
        """Hook for diagnostics (called when no debug event arrived within poll_ms)."""

    def _handle(self, ev: DEBUG_EVENT) -> int:
        code = ev.dwDebugEventCode
        if code == DEBUG_EVENT_EXCEPTION:
            key = f"exc {ev.u.Exception.ExceptionRecord.ExceptionCode & 0xFFFFFFFF:#x}"
        else:
            key = str(code)
        self.events[key] = self.events.get(key, 0) + 1
        if code == CREATE_PROCESS_DEBUG_EVENT:
            if ev.u.CreateProcessInfo.hFile:
                k32.CloseHandle(ev.u.CreateProcessInfo.hFile)
            return DBG_CONTINUE
        if code == LOAD_DLL_DEBUG_EVENT:
            if ev.u.LoadDll.hFile:
                k32.CloseHandle(ev.u.LoadDll.hFile)
            return DBG_CONTINUE
        if code == EXIT_THREAD_DEBUG_EVENT:
            self.unrepaired_dep.pop(ev.dwThreadId, None)          # review N4: no stale entries
        if code != DEBUG_EVENT_EXCEPTION:
            return DBG_CONTINUE
        info = ev.u.Exception
        rec = info.ExceptionRecord
        exc = rec.ExceptionCode & 0xFFFFFFFF
        if exc == STATUS_BREAKPOINT and not self._initial_bp_seen:
            self._initial_bp_seen = True  # the attach breakpoint injected by DebugActiveProcess
            return DBG_CONTINUE
        dep = exc == STATUS_ACCESS_VIOLATION and rec.NumberParameters >= 2 and rec.ExceptionInformation[0] == 8
        if info.dwFirstChance:
            if dep:
                if self._repair(rec.ExceptionInformation[1], ev.dwThreadId, rec.ExceptionAddress or 0):
                    return DBG_CONTINUE
                # not repairable: keep the caller NOW (at second chance [RSP] is inside the exception
                # dispatcher), and log it, since Office may report the fault to WER itself and exit
                # without a second chance ever reaching this debugger (2026-11-23 17:22:24, pid 3208)
                start = self._find_thunk(rec.ExceptionInformation[1], rec.ExceptionAddress or 0)
                self.unrepaired_dep[ev.dwThreadId] = caller_of(self._h, ev.dwThreadId, start) or "?"
                self.log(f"crashguard: DEP fault at {rec.ExceptionInformation[1]:#x} (rip "
                         f"{rec.ExceptionAddress or 0:#x}) NOT repaired, caller at first chance "
                         f"{self.unrepaired_dep[ev.dwThreadId]}")
            return DBG_EXCEPTION_NOT_HANDLED
        # second chance: Word would crash now -> describe and terminate before WER sees it
        self.crash = (f"unhandled exception {exc:#010x} at {rec.ExceptionAddress or 0:#x} "
                      f"params={[hex(rec.ExceptionInformation[i]) for i in range(min(rec.NumberParameters, 3))]}"
                      f" tid={ev.dwThreadId}")
        if dep:
            self.crash += (f" (DEP, not repaired; caller at first chance "
                           f"{self.unrepaired_dep.get(ev.dwThreadId, '?')})")
        self.unrepaired_dep.pop(ev.dwThreadId, None)
        self.log("crashguard: " + self.crash + " -> terminating automation Word " + str(self.pid))
        k32.TerminateProcess(self._h, 0xDEAD)
        return DBG_CONTINUE

    def _read(self, addr: int, n: int) -> bytes:
        buf = ctypes.create_string_buffer(n)
        got = ctypes.c_size_t()
        if n <= 0 or not k32.ReadProcessMemory(self._h, ctypes.c_void_p(addr), buf, n, ctypes.byref(got)):
            return b""
        return buf.raw[:got.value]

    def _find_thunk(self, addr: int, rip: int) -> int | None:
        """Start of the VBE7 thunk a DEP fault at addr (instruction at rip) belongs to, else None."""
        probe = fault_probe(addr, rip)
        if probe is None:
            return None
        base = probe - THUNK_MAX
        buf = self._read(base, addr + len(THUNK_PROLOGUE) - base)
        if not buf:                                               # the page before may be uncommitted
            base = probe & ~0xFFF
            buf = self._read(base, addr + len(THUNK_PROLOGUE) - base)
        start = thunk_start(buf, base, probe)
        if start is None:
            return None
        return start

    def _repair(self, addr: int, tid: int = 0, rip: int = 0) -> bool:
        """A DEP fault at addr inside a live VBE7 thunk in private committed memory (at its start; further in
        because its page lost execute again; or an instruction running on into the next page): the thunk's
        page and the faulting page are made executable again, and execution continues."""
        mbi = MBI()
        if not k32.VirtualQueryEx(self._h, ctypes.c_void_p(addr), ctypes.byref(mbi), ctypes.sizeof(mbi)):
            return False
        if mbi.State != MEM_COMMIT or mbi.Type != MEM_PRIVATE or mbi.Protect in EXEC_PROTECT:
            return False
        start = self._find_thunk(addr, rip)
        if start is None:
            return False
        fixed = []
        for page in thunk_pages(start, addr):
            pm = MBI()
            if not k32.VirtualQueryEx(self._h, ctypes.c_void_p(page), ctypes.byref(pm), ctypes.sizeof(pm)):
                continue
            if pm.State != MEM_COMMIT or pm.Type != MEM_PRIVATE or pm.Protect in EXEC_PROTECT:
                continue
            old = wintypes.DWORD()
            if k32.VirtualProtectEx(self._h, ctypes.c_void_p(page), 0x1000, PAGE_EXECUTE_READWRITE,
                                    ctypes.byref(old)):
                k32.FlushInstructionCache(self._h, ctypes.c_void_p(page), 0x1000)
                fixed.append((page, old.value))
        if (addr & ~0xFFF) not in [pg for pg, _ in fixed]:
            if fixed:                                             # review N4: never a silent protect change
                self.log(f"crashguard: DEP fault at {addr:#x}: pages "
                         f"{' '.join(f'{pg:#x}' for pg, _ in fixed)} made executable, but not the fault page")
            return False
        msg = (f"{time.strftime('%H:%M:%S')} repaired DEP fault at {addr:#x} (page protect {mbi.Protect:#x}, "
               f"alloc protect {mbi.AllocationProtect:#x}, alloc base {mbi.AllocationBase or 0:#x}"
               f"{'' if start == addr else f', inside the thunk at {start:#x}'}"
               f"{', pages ' + ' '.join(f'{pg:#x}' for pg, _ in fixed) if len(fixed) > 1 else ''}"
               f"{', caller ' + (caller_of(self._h, tid, start) or '?') if tid else ''})")
        self.repairs.append(msg)
        self.log("crashguard: " + msg)
        return True
