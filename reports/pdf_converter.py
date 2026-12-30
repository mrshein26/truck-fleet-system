import os
import shutil
import subprocess
import tempfile


def convert_xlsx_bytes_to_pdf(xlsx_bytes):
    soffice_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice_bin:
        return None, (
            "LibreOffice (`libreoffice` / `soffice`) မတွေ့ရှိပါ။ "
            "Streamlit Cloud ၏ `packages.txt` ထဲတွင် `libreoffice` ထည့်သွင်းပြီး Reboot လုပ်ပေးပါ။"
        )
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = os.path.join(tmpdir, "report.xlsx")
        out_path = os.path.join(tmpdir, "report.pdf")
        with open(in_path, "wb") as f:
            f.write(xlsx_bytes)
        cmd = [
            soffice_bin,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            in_path,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if res.returncode != 0 or not os.path.exists(out_path):
            return None, f"PDF ပြောင်းလဲခြင်း မအောင်မြင်ပါ: {res.stderr or res.stdout}"
        with open(out_path, "rb") as f:
            return f.read(), None
