"""
TEST OFFLINE — jalankan ini di komputer lokal sebelum deploy ke Render.

Cara pakai:
    pip install python-pptx flask
    python test_local.py

Akan menghasilkan 3 file:
    test_msa.pptx        ← dari PDF MSA / Five Elements
    test_ca_select.pptx  ← dari PDF CA Select / Life Projects
    test_minimal.pptx    ← test dengan field seminimal mungkin

Buka ketiganya di PowerPoint/LibreOffice untuk verifikasi visual.
"""

import json
import os
import sys

# Pastikan generate_pptx.py ada di folder yang sama
sys.path.insert(0, os.path.dirname(__file__))
from generate_pptx import generate_capital_call_pptx


# ─────────────────────────────────────────────────────────────────────────────
# TEST CASE 1 — MSA Venture Fund III (Five Elements Capital)
# Ini adalah output Claude yang dihasilkan dari PDF:
# MSA_VFIII_-_DN18_Five_Elements_Capital_Pte_Ltd.pdf
# ─────────────────────────────────────────────────────────────────────────────
msa_data = {
    "fund_name":           "MSA Venture Fund III L.P.",
    "lp_name":             "Five Elements Capital Pte Ltd",
    "notice_date":         "April 1, 2026",
    "due_date":            "April 17, 2026",
    "amount_due":          "4986.30",
    "capital_commitment":  "1000000.00",
    "drawn_capital":       "904715.24",
    "undrawn_commitment":  "95284.76",
    "drawdown_number":     "Drawdown Notice #18",
    "investment_target":   "MSA Venture Fund III L.P. — Management Fee",
    "investment_type":     "Management Fee",
    "fund_manager":        "",
    "equalization_note":   "",
    "call_breakdown": {
        "investments":           "",
        "management_fee":        "4986.30",
        "equalization_interest": "",
        "description":           "Management Fee"
    },
    "source_bank":         "",          # tidak ada di PDF — diisi manual oleh user
    "source_account":      "",          # tidak ada di PDF — diisi manual oleh user
    "beneficiary_bank":    "East-West Bank",
    "beneficiary_address": "9300 Flair Drive, 4th Fl. El Monte, CA 91731",
    "beneficiary_account": "8003211862",
    "beneficiary_swift":   "EWBKUS66XXX",
    "beneficiary_aba":     "",
    "reference":           "Five Elements Capital Pte Ltd",
    "wire_warning":        "Payment must be sent from an account in the exact name of the Limited Partner. After wiring, provide SWIFT/federal reference to MSAVFIII@langhamhall.com",
    "signatories": [
        {"role": "Prepared by",     "name": "Yopi Ivanda"},
        {"role": "Approved by",     "name": "Kimin Tanoto"},
        {"role": "Acknowledged by", "name": "Fiona Tanoto"}
    ],
    "call_history": []  # kosong = slide 3 tampil stat box saja
}


# ─────────────────────────────────────────────────────────────────────────────
# TEST CASE 2 — CA Select Co-Investments (Life Projects Eternals)
# Ini adalah output Claude yang dihasilkan dari PDF:
# 2026_04_09_Capital_Call_Notice__1_.pdf
# ─────────────────────────────────────────────────────────────────────────────
ca_select_data = {
    "fund_name":           "CA Select Co-Investments 2024 (Cayman Feeder), LP",
    "lp_name":             "Life Projects Eternals Pte. Ltd.",
    "notice_date":         "April 03, 2026",
    "due_date":            "April 9, 2026",
    "amount_due":          "288742.95",
    "capital_commitment":  "1000000.00",
    "drawn_capital":       "271081.16",
    "undrawn_commitment":  "728918.84",
    "drawdown_number":     "",
    "investment_target":   "CA Select Co-Investments 2024 (Cayman Feeder), LP — Cambridge Associates / State Street",
    "investment_type":     "Investments / expenses + Management fees + Equalization interest",
    "fund_manager":        "Cambridge Associates / State Street",
    "equalization_note":   "Equalization interest calculated per section 2.2.5 of the Amended and Restated LPA as of September 30, 2024.",
    "call_breakdown": {
        "investments":           "271081.16",
        "management_fee":        "10383.56",
        "equalization_interest": "7278.23",
        "description":           "Investments / expenses + Management fees + Equalization interest"
    },
    "source_bank":         "",          # tidak ada di PDF — diisi manual
    "source_account":      "",          # tidak ada di PDF — diisi manual
    "beneficiary_bank":    "SVB, a division of First Citizens Bank",
    "beneficiary_address": "239 Fayetteville St, RALEIGH, NC 27601, United States",
    "beneficiary_account": "3304473216",
    "beneficiary_swift":   "SVBKUS6S",
    "beneficiary_aba":     "121140399",
    "reference":           "Life Projects Eternals Pte. Ltd.",
    "wire_warning":        "Funds must be received from an account in the exact name of the Investor as stated in the Subscription Agreement.",
    "signatories": [
        {"role": "Prepared by",     "name": "Yopi Ivanda"},
        {"role": "Approved by",     "name": "Kimin Tanoto"},
        {"role": "Acknowledged by", "name": "Fiona Tanoto"}
    ],
    "call_history": []
}


# ─────────────────────────────────────────────────────────────────────────────
# TEST CASE 3 — Minimal (hanya field wajib, sisanya kosong)
# Berguna untuk test ketahanan kode saat Claude output tidak lengkap
# ─────────────────────────────────────────────────────────────────────────────
minimal_data = {
    "fund_name":  "Test Fund LP",
    "lp_name":    "Test Investor Pte Ltd",
    "due_date":   "May 1, 2026",
    "amount_due": "50000.00",
    # semua field lain tidak ada
}


# ─────────────────────────────────────────────────────────────────────────────
# JALANKAN TEST
# ─────────────────────────────────────────────────────────────────────────────
def run_test(name, data, filename):
    print(f"\n{'='*55}")
    print(f"  Generating: {filename}")
    print(f"  Fund  : {data.get('fund_name', '(kosong)')}")
    print(f"  LP    : {data.get('lp_name', '(kosong)')}")
    print(f"  Amount: {data.get('amount_due', '(kosong)')}")
    print(f"{'='*55}")

    try:
        pptx_bytes = generate_capital_call_pptx(data)
        with open(filename, "wb") as f:
            f.write(pptx_bytes)
        size_kb = len(pptx_bytes) / 1024
        print(f"  ✓ SUKSES — {filename} ({size_kb:.1f} KB)")
    except Exception as e:
        print(f"  ✗ GAGAL  — {e}")
        import traceback; traceback.print_exc()


if __name__ == "__main__":
    run_test("MSA",      msa_data,       "test_msa.pptx")
    run_test("CA Select", ca_select_data, "test_ca_select.pptx")
    run_test("Minimal",  minimal_data,   "test_minimal.pptx")

    print("\n" + "─"*55)
    print("  Semua file generated. Buka di PowerPoint untuk cek visual.")
    print("  test_msa.pptx       ← Five Elements / MSA")
    print("  test_ca_select.pptx ← Life Projects / CA Select")
    print("  test_minimal.pptx   ← Fallback test")
    print("─"*55 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# BONUS: Test Flask endpoint secara lokal
#
# 1. Jalankan server:        python app.py
# 2. Di terminal lain, test: python test_local.py --server
#
# ─────────────────────────────────────────────────────────────────────────────
if "--server" in sys.argv:
    import requests, base64

    BASE_URL = "http://localhost:5000"
    print("\nTest Flask server di", BASE_URL)

    # Health check
    r = requests.get(f"{BASE_URL}/health")
    print("  /health:", r.json())

    # Generate via base64 endpoint
    r = requests.post(
        f"{BASE_URL}/generate-base64",
        json=msa_data,
        headers={"Content-Type": "application/json"}
    )
    if r.ok:
        resp = r.json()
        pptx_bytes = base64.b64decode(resp["base64"])
        with open("test_server_response.pptx", "wb") as f:
            f.write(pptx_bytes)
        print(f"  /generate-base64: OK — {resp['filename']} ({resp['size_bytes']:,} bytes)")
        print("  File: test_server_response.pptx")
    else:
        print(f"  ERROR: {r.status_code} — {r.text}")