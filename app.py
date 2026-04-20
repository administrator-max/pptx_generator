"""
Flask API server for PPTX generation.
Make.com calls POST /generate with Claude's JSON output.
Returns the .pptx file as a binary download.

Deploy free on: Railway, Render, or Fly.io
"""

from flask import Flask, request, jsonify, send_file
from generate_pptx import generate_capital_call_pptx
import io
import os
import logging
from datetime import datetime

app = Flask(__name__)
logging.basicConfig(level=logging.INFO)

# Optional: simple bearer token auth (set PPTX_API_KEY env var on Railway/Render)
API_KEY = os.environ.get("PPTX_API_KEY", "")


def check_auth():
    if not API_KEY:
        return True  # no key configured = open (fine for internal use)
    auth = request.headers.get("Authorization", "")
    return auth == f"Bearer {API_KEY}"


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "time": datetime.utcnow().isoformat()})


@app.route("/generate", methods=["POST"])
def generate():
    """
    POST /generate
    Body: JSON (Claude extraction output)
    Returns: .pptx file download

    Expected JSON fields (all optional, graceful fallback if missing):
      fund_name, lp_name, notice_date, due_date, amount_due,
      capital_commitment, drawn_capital, undrawn_commitment,
      drawdown_number, investment_target, investment_type, fund_manager,
      call_breakdown: {investments, management_fee, equalization_interest},
      source_bank, source_account,
      beneficiary_bank, beneficiary_address, beneficiary_aba,
      beneficiary_swift, beneficiary_account, reference, wire_warning,
      signatories: [{role, name}, ...],
      call_history: [{label, description, amount, date, is_current}, ...]
    """
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401

    if not request.is_json:
        return jsonify({"error": "Content-Type must be application/json"}), 400

    data = request.get_json()
    if not data:
        return jsonify({"error": "Empty body"}), 400

    # Log key fields for debugging
    app.logger.info(f"Generating PPTX for: {data.get('lp_name')} / {data.get('fund_name')}")

    try:
        pptx_bytes = generate_capital_call_pptx(data)
    except Exception as e:
        app.logger.error(f"PPTX generation failed: {e}", exc_info=True)
        return jsonify({"error": str(e)}), 500

    # Build filename: "File PPTX - Convert Date DDMM"
    now = datetime.utcnow()
    filename = f"File PPTX - Convert Date {now.strftime('%d%m')}.pptx"

    return send_file(
        io.BytesIO(pptx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        as_attachment=True,
        download_name=filename
    )


@app.route("/generate-base64", methods=["POST"])
def generate_base64():
    """
    Same as /generate but returns JSON with base64-encoded PPTX.
    Easier to handle in Make.com HTTP module without binary parsing.

    Response: {"filename": "...", "base64": "...", "size_bytes": N}
    """
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401

    if not request.is_json:
        return jsonify({"error": "Content-Type must be application/json"}), 400

    data = request.get_json()
    if not data:
        return jsonify({"error": "Empty body"}), 400

    app.logger.info(f"Generating PPTX (base64) for: {data.get('lp_name')} / {data.get('fund_name')}")

    try:
        pptx_bytes = generate_capital_call_pptx(data)
    except Exception as e:
        app.logger.error(f"PPTX generation failed: {e}", exc_info=True)
        return jsonify({"error": str(e)}), 500

    import base64
    now = datetime.utcnow()
    filename = f"File PPTX - Convert Date {now.strftime('%d%m')}.pptx"
    b64 = base64.b64encode(pptx_bytes).decode("utf-8")

    return jsonify({
        "filename": filename,
        "base64": b64,
        "size_bytes": len(pptx_bytes)
    })


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
