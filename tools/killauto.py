"""Kill leftover WINWORD.EXE processes started via COM automation (/Automation -Embedding)."""
import subprocess

PS = ("Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" | "
      "Where-Object { $_.CommandLine -match '/Automation' } | "
      "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }")


def kill_automation_word() -> None:
    subprocess.run(["powershell", "-NoProfile", "-Command", PS], check=False, capture_output=True)
