"""Isolated runtime hardware detector for APA7 Turbo Suite."""

from __future__ import annotations

import ctypes
import os
import platform
from typing import Any, Dict, Optional

try:
    import psutil  # type: ignore

    _HAS_PSUTIL = True
except ImportError:
    psutil = None  # type: ignore
    _HAS_PSUTIL = False


def _detect_cpu_model() -> str:
    """Return a clean human-readable CPU model string."""
    system = platform.system()
    if system == "Windows":
        try:
            import winreg

            key_path = r"HARDWARE\DESCRIPTION\System\CentralProcessor\0"
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path) as key:
                name, _ = winreg.QueryValueEx(key, "ProcessorNameString")
                cleaned = " ".join(str(name).split())
                if cleaned:
                    return cleaned
        except Exception:
            pass
    elif system == "Linux":
        try:
            with open("/proc/cpuinfo", "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    if line.lower().startswith("model name") and ":" in line:
                        return " ".join(line.split(":", 1)[1].split())
        except Exception:
            pass

    fallback = platform.processor() or os.environ.get("PROCESSOR_IDENTIFIER") or "CPU Desconocida"
    return " ".join(str(fallback).split())


def _windows_memory_gb() -> tuple[float, float]:
    """Query total and available RAM in GiB via Win32 GlobalMemoryStatusEx."""

    class MEMORYSTATUSEX(ctypes.Structure):
        _fields_ = [
            ("dwLength", ctypes.c_ulong),
            ("dwMemoryLoad", ctypes.c_ulong),
            ("ullTotalPhys", ctypes.c_ulonglong),
            ("ullAvailPhys", ctypes.c_ulonglong),
            ("ullTotalPageFile", ctypes.c_ulonglong),
            ("ullAvailPageFile", ctypes.c_ulonglong),
            ("ullTotalVirtual", ctypes.c_ulonglong),
            ("ullAvailVirtual", ctypes.c_ulonglong),
            ("sullAvailExtendedVirtual", ctypes.c_ulonglong),
        ]

    stat = MEMORYSTATUSEX()
    stat.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
    if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
        gib = 1024.0 ** 3
        return round(stat.ullTotalPhys / gib, 2), round(stat.ullAvailPhys / gib, 2)
    return 4.0, 2.0


def _detect_ram_gb() -> tuple[float, float, bool]:
    """Return (ram_total_gb, ram_free_gb, used_psutil)."""
    if _HAS_PSUTIL and psutil is not None:
        try:
            vm = psutil.virtual_memory()
            gib = 1024.0 ** 3
            return round(vm.total / gib, 2), round(vm.available / gib, 2), True
        except Exception:
            pass

    if platform.system() == "Windows":
        try:
            total, free = _windows_memory_gb()
            return total, free, False
        except Exception:
            pass

    if platform.system() == "Linux":
        try:
            meminfo: Dict[str, int] = {}
            with open("/proc/meminfo", "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    parts = line.split(":")
                    if len(parts) == 2:
                        val = parts[1].strip().split()[0]
                        if val.isdigit():
                            meminfo[parts[0].strip()] = int(val)
            if "MemTotal" in meminfo:
                total_kb = meminfo["MemTotal"]
                avail_kb = meminfo.get("MemAvailable", meminfo.get("MemFree", total_kb // 2))
                return round(total_kb / (1024.0 ** 2), 2), round(avail_kb / (1024.0 ** 2), 2), False
        except Exception:
            pass

    return 4.0, 2.0, False


def _compute_optimal_workers(
    logical_cores: int, ram_total_gb: float, ram_free_gb: float
) -> int:
    """Compute safe parallel worker count based on logical threads and free/total RAM."""
    if logical_cores <= 1:
        return 1

    if ram_total_gb <= 8.5 or ram_free_gb < 2.5:
        if ram_free_gb < 1.5 or ram_total_gb <= 4.5:
            workers = 1
        else:
            workers = min(2, logical_cores)
    elif ram_total_gb >= 15.5:
        by_free_ram = max(2, int(ram_free_gb // 0.6))
        workers = min(logical_cores, by_free_ram)
        if ram_free_gb >= 3.0:
            workers = max(workers, min(logical_cores, 4))
    else:
        workers = min(max(2, logical_cores // 2), 6, max(1, int(ram_free_gb)))

    return max(1, min(logical_cores, workers))


def get_hardware_profile() -> Dict[str, Any]:
    """Inspect runtime CPU, cores, RAM, OS and calculate optimal worker count."""
    logical_cores = os.cpu_count() or 1
    physical_cores: Optional[int] = None
    if _HAS_PSUTIL and psutil is not None:
        try:
            physical_cores = psutil.cpu_count(logical=False)
        except Exception:
            physical_cores = None
    if not physical_cores or physical_cores < 1:
        physical_cores = max(1, logical_cores // 2)

    ram_total_gb, ram_free_gb, used_psutil = _detect_ram_gb()
    optimal_workers = _compute_optimal_workers(logical_cores, ram_total_gb, ram_free_gb)

    return {
        "cpu_model": _detect_cpu_model(),
        "physical_cores": int(physical_cores),
        "logical_cores": int(logical_cores),
        "ram_total_gb": ram_total_gb,
        "ram_free_gb": ram_free_gb,
        "os": f"{platform.system()} {platform.release()} ({platform.machine()})",
        "optimal_workers": optimal_workers,
        "psutil_available": used_psutil,
    }


def print_hardware_telemetry(profile: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Print a single clean telemetry line summarizing hardware and worker allocation."""
    if profile is None:
        profile = get_hardware_profile()
    mode_tag = "psutil" if profile.get("psutil_available") else "fallback-std"
    line = (
        f"[HW] {profile['cpu_model']} | "
        f"{profile['physical_cores']}C/{profile['logical_cores']}T | "
        f"RAM {profile['ram_free_gb']:.1f}/{profile['ram_total_gb']:.1f} GB libre ({mode_tag}) | "
        f"SO: {profile['os']} | "
        f"Workers óptimos: {profile['optimal_workers']}"
    )
    print(line, flush=True)
    return profile


if __name__ == "__main__":
    print_hardware_telemetry()
