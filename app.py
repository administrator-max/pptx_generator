"""
pptx_converter — Capital Call PPTX generator (Flask service for Render).

Endpoints:
  GET  /health             → liveness check
  GET  /entities           → introspect registered LP entities
  POST /generate           → returns binary .pptx (Content-Type: officedocument)
  POST /generate-base64    → returns JSON {pptx_base64, filename, entity}

Request payload contract — see samples/payload_*.json.
The 'lp_entity' field (one of '5E', 'ATH', 'LPE') is preferred; if absent we
fall back to entity_profiles.detect_entity_from_lp_name(payload['lp_name']).
"""
import io
import os
import base64
import logging
import traceback
from datetime import datetime

from flask import Flask, request, jsonify, send_file

from entity_profiles import (
    resolve,
    reconcile_call_breakdown,
    ENTITY_PROFILES,
)
from generate_pptx import generate_capital_call_pptx
from slide3_builders import MAX_MATRIX_ROWS_PER_PAGE, paginate_matrix


# ─── App setup ──────────────────────────────────────────────────────────────

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024   # 5 MB hard cap
app.config["JSON_SORT_KEYS"] = False

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s — %(message)s",
)
log = app.logger


# ─── Internal helpers ───────────────────────────────────────────────────────

def _validate_and_resolve(payload: dict):
    """Resolve entity profile, then run reconciliation. Raises ValueError."""
    profile = resolve(payload)
    err = reconcile_call_breakdown(payload, profile)
    if err:
        raise ValueError(f"Reconciliation failed for {profile.code}: {err}")
    return profile


def _safe_filename(profile, payload) -> str:
    notice = (payload.get("notice_date") or "").replace(",", "").replace(" ", "_")
    if not notice:
        notice = datetime.utcnow().strftime("%Y%m%d")
    return f"CapitalCall_{profile.code}_{notice}.pptx"


def _error_response(exc: Exception, status: int):
    body = {"error": str(exc), "type": exc.__class__.__name__}
    if app.debug:
        body["traceback"] = traceback.format_exc()
    return jsonify(body), status


# ─── Routes ─────────────────────────────────────────────────────────────────

@app.route("/", methods=["GET"])
def root():
    return jsonify({
        "service": "pptx_converter",
        "version": "stage2-paginated",
        "entities": list(ENTITY_PROFILES.keys()),
        "max_matrix_rows_per_page": MAX_MATRIX_ROWS_PER_PAGE,
        "endpoints": ["/health", "/entities", "/generate", "/generate-base64"],
    }), 200


@app.route("/health", methods=["GET"])
def health():
    return jsonify({
        "status": "ok",
        "service": "pptx_converter",
        "entities_registered": len(ENTITY_PROFILES),
    }), 200


@app.route("/entities", methods=["GET"])
def entities():
    """Introspection — useful for Apps Script to verify profile sync."""
    return jsonify({
        code: {
            "legal_name": p.legal_name,
            "display_short": p.display_short,
            "source_bank": p.source_bank,
            "source_account": p.source_account,
            "slide3_layout": p.slide3_layout,
            "accounting": {
                "distribution_sign": p.accounting.distribution_sign,
                "equalization_supported": p.accounting.equalization_supported,
                "reconcile_tolerance": p.accounting.reconcile_tolerance,
            },
            "funds": [
                {
                    "short": f.short,
                    "full": f.full,
                    "committed": f.committed,
                    "aliases": list(f.aliases),
                    "excludes_from_remaining": f.excludes_from_remaining,
                }
                for f in p.funds
            ],
            "default_signers": [
                {"role": s.role, "name": s.name} for s in p.default_signers
            ],
        }
        for code, p in ENTITY_PROFILES.items()
    }), 200


@app.route("/generate", methods=["POST"])
def generate():
    """Returns binary PPTX file as octet stream."""
    try:
        payload = request.get_json(force=True, silent=False)
        if not payload:
            return jsonify({"error": "Empty JSON payload"}), 400

        profile = _validate_and_resolve(payload)

        # Log a brief diagnostic (no PII, no full payload)
        matrix = payload.get("portfolio_matrix") or {}
        n_pages = len(paginate_matrix(matrix, profile.slide3_layout))
        log.info(f"/generate entity={profile.code} fund={payload.get('fund_name','?')[:40]} "
                 f"amount={payload.get('amount_due','?')} matrix_pages={n_pages}")

        pptx_bytes = generate_capital_call_pptx(payload, profile)

        return send_file(
            io.BytesIO(pptx_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            as_attachment=True,
            download_name=_safe_filename(profile, payload),
        )
    except ValueError as e:
        log.warning(f"/generate 422: {e}")
        return _error_response(e, 422)
    except Exception as e:
        log.exception("/generate 500")
        return _error_response(e, 500)


@app.route("/generate-base64", methods=["POST"])
def generate_base64():
    """Returns JSON {entity, filename, size_bytes, pptx_base64}."""
    try:
        payload = request.get_json(force=True, silent=False)
        if not payload:
            return jsonify({"error": "Empty JSON payload"}), 400

        profile = _validate_and_resolve(payload)
        matrix = payload.get("portfolio_matrix") or {}
        n_pages = len(paginate_matrix(matrix, profile.slide3_layout))
        log.info(f"/generate-base64 entity={profile.code} matrix_pages={n_pages}")

        pptx_bytes = generate_capital_call_pptx(payload, profile)

        return jsonify({
            "entity": profile.code,
            "filename": _safe_filename(profile, payload),
            "size_bytes": len(pptx_bytes),
            "matrix_pages": n_pages,
            "total_slides": 4 + n_pages,
            "pptx_base64": base64.b64encode(pptx_bytes).decode("ascii"),
        }), 200
    except ValueError as e:
        log.warning(f"/generate-base64 422: {e}")
        return _error_response(e, 422)
    except Exception as e:
        log.exception("/generate-base64 500")
        return _error_response(e, 500)


# ─── Error handlers ─────────────────────────────────────────────────────────

@app.errorhandler(413)
def payload_too_large(e):
    return jsonify({"error": "Payload exceeds 5 MB limit"}), 413


@app.errorhandler(404)
def not_found(e):
    return jsonify({
        "error": "Not found",
        "available_endpoints": ["/", "/health", "/entities", "/generate", "/generate-base64"],
    }), 404


# ─── Entry point for local dev (Render uses gunicorn) ───────────────────────

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    app.run(host="0.0.0.0", port=port, debug=False)
