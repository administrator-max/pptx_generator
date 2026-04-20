# Capital Call PPTX Generator — Deployment Guide

Service ini menerima JSON dari Make.com (hasil ekstraksi Claude dari PDF),
lalu mengembalikan file `.pptx` siap pakai — 5 slide, desain sama persis
dengan template yang sudah ada.

---

## File Structure

```
capital_call_pptx_service/
├── app.py              ← Flask server (endpoint Make.com memanggil)
├── generate_pptx.py    ← Engine pembuat PPTX (5 slide builder)
├── requirements.txt    ← Dependencies Python
├── Procfile            ← Start command untuk Render/Railway
├── sample_data.json    ← Contoh JSON input (MSA & CA Select)
└── README.md           ← File ini
```

---

## Deploy ke Render (Gratis)

### Langkah 1 — Push ke GitHub

```bash
git init
git add .
git commit -m "initial: capital call pptx service"
git remote add origin https://github.com/USERNAME/capital-call-pptx.git
git push -u origin main
```

### Langkah 2 — Buat Web Service di Render

1. Buka https://render.com → **New** → **Web Service**
2. Connect repo GitHub yang sudah di-push
3. Isi konfigurasi:

| Field | Value |
|---|---|
| **Environment** | Python 3 |
| **Build Command** | `pip install -r requirements.txt` |
| **Start Command** | `gunicorn app:app --bind 0.0.0.0:$PORT --workers 2 --timeout 60` |
| **Plan** | Free |

4. (Opsional) Tambahkan Environment Variable:
   - `PPTX_API_KEY` = secret token bebas, misal `gc-pptx-2026`
   - Nanti di Make.com tambahkan header: `Authorization: Bearer gc-pptx-2026`

5. Klik **Deploy** — tunggu ~2 menit hingga status **Live**

6. Catat URL service, contoh: `https://capital-call-pptx.onrender.com`

---

## Endpoint API

### `GET /health`
Cek apakah service jalan.
```
curl https://capital-call-pptx.onrender.com/health
→ {"status": "ok", "time": "2026-04-12T..."}
```

### `POST /generate`
Terima JSON, kembalikan file `.pptx` sebagai binary download.

```bash
curl -X POST https://capital-call-pptx.onrender.com/generate \
  -H "Content-Type: application/json" \
  -H "Authorization: Bearer gc-pptx-2026" \
  -d @sample_data.json \
  --output "output.pptx"
```

### `POST /generate-base64`  ← **Direkomendasikan untuk Make.com**
Sama seperti `/generate`, tapi mengembalikan JSON berisi PPTX dalam
format base64. Lebih mudah diproses di Make.com tanpa parsing binary.

```bash
curl -X POST https://capital-call-pptx.onrender.com/generate-base64 \
  -H "Content-Type: application/json" \
  -H "Authorization: Bearer gc-pptx-2026" \
  -d @sample_data.json
```

Response:
```json
{
  "filename": "File PPTX - Convert Date 1204.pptx",
  "base64": "UEsDBBQAAAAIA...",
  "size_bytes": 37448
}
```

---

## Konfigurasi di Make.com

### Module: HTTP → Make a request

| Field | Value |
|---|---|
| **URL** | `https://capital-call-pptx.onrender.com/generate-base64` |
| **Method** | POST |
| **Headers** | `Content-Type: application/json` |
| **Headers** | `Authorization: Bearer gc-pptx-2026` |
| **Body type** | Raw |
| **Content type** | JSON (application/json) |
| **Request content** | JSON output dari Claude module sebelumnya |

### Module berikutnya: Google Drive → Upload a file

Gunakan output dari HTTP module:
- **File name**: `{{http_module.filename}}`  
- **Data**: `{{base64ToBinary(http_module.base64)}}`
- **Folder**: ID Folder PPTX (`1BDXR1odJU7eqeWpuANqF6aGHLVQ1m-D4`)

---

## JSON Input — Field Reference

```json
{
  "fund_name":            "Nama fund lengkap",
  "lp_name":              "Nama LP / investor",
  "notice_date":          "April 1, 2026",
  "due_date":             "April 17, 2026",
  "amount_due":           "4,986.30",
  "capital_commitment":   "1,000,000.00",
  "drawn_capital":        "904,715.24",
  "undrawn_commitment":   "95,284.76",
  "drawdown_number":      "Drawdown Notice #18",
  "investment_target":    "Fund — Management Fee",
  "investment_type":      "Management Fee",
  "fund_manager":         "Nama fund manager (opsional)",
  "equalization_note":    "Catatan equalization (opsional)",

  "call_breakdown": {
    "investments":          "271,081.16",
    "management_fee":       "10,383.56",
    "equalization_interest":"7,278.23",
    "description":          "Deskripsi singkat"
  },

  "source_bank":          "Barclays",
  "source_account":       "72594433",

  "beneficiary_bank":     "East-West Bank",
  "beneficiary_address":  "9300 Flair Drive, 4th Fl. El Monte, CA 91731",
  "beneficiary_aba":      "121140399",
  "beneficiary_swift":    "EWBKUS66XXX",
  "beneficiary_account":  "8003211862",
  "reference":            "Five Elements Capital Pte Ltd",
  "wire_warning":         "Teks peringatan wire transfer...",

  "signatories": [
    {"role": "Prepared by",     "name": "Yopi Ivanda"},
    {"role": "Approved by",     "name": "Kimin Tanoto"},
    {"role": "Acknowledged by", "name": "Fiona Tanoto"}
  ],

  "call_history": [
    {
      "label":       "1st",
      "description": "Capital Call",
      "amount":      "538,282",
      "date":        "Sep 2022",
      "is_current":  false
    },
    {
      "label":       "15th",
      "description": "Management Fee",
      "amount":      "4,986",
      "date":        "Apr 2026",
      "is_current":  true
    }
  ]
}
```

**Semua field opsional** — jika kosong atau tidak ada, slide tetap
dirender dengan graceful fallback (kosong / "—").

---

## Catatan Penting

- **Free tier Render**: service "sleep" setelah 15 menit idle.
  Request pertama setelah tidur butuh ~30 detik cold start.
  Untuk Make.com, set timeout HTTP module ke 60 detik.
- **Render free disk**: ephemeral — jangan simpan file di disk.
  Service ini sudah 100% stateless (output langsung ke response).
- Jika butuh selalu online, upgrade ke Render Starter ($7/bulan)
  atau pindah ke Railway (free $5 credit/bulan).
