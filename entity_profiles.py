"""
entity_profiles.py — single source of truth for LP entity routing.
"""
from dataclasses import dataclass
from typing import Optional, Tuple


@dataclass(frozen=True)
class Palette:
    navy_dark: str
    navy_deep: str
    navy_mid: str
    gold:      str
    gold_light:str
    slide_bg:  str
    alt_row:   str


@dataclass(frozen=True)
class AccountingConventions:
    distribution_sign: str = "minus"        # "minus" → -$X | "parentheses" → ($X)
    mgmt_fee_in_invested: bool = True
    equalization_supported: bool = False
    reconcile_tolerance: float = 0.01


@dataclass(frozen=True)
class Signer:
    role: str
    name: str
    email: str = ""


@dataclass(frozen=True)
class Fund:
    """A fund inside an entity's portfolio.
    excludes_from_remaining: e.g., TIFF QRT management fee — show "—" in remaining
    """
    short: str
    full: str
    committed: float
    aliases: Tuple[str, ...] = ()
    excludes_from_remaining: bool = False


@dataclass(frozen=True)
class EntityProfile:
    code: str
    legal_name: str
    display_short: str
    source_bank: str
    source_account: str
    default_signers: Tuple[Signer, ...]
    palette: Palette
    accounting: AccountingConventions
    funds: Tuple[Fund, ...]                 # canonical order in slide-3 matrix
    slide3_layout: str                      # "calls_as_rows" | "funds_as_rows" | "calls_as_rows_with_total"
    email_accent_hex: str
    email_header_hex: str


# ─── Palettes ──────────────────────────────────────────────────────────────

PALETTE_5E = Palette(
    navy_dark="1B2B5E", navy_deep="1E3A6E", navy_mid="2D3F7B",
    gold="C9A84C", gold_light="E8C96A",
    slide_bg="FFFFFF", alt_row="E8ECF4",
)
PALETTE_ATH = Palette(
    navy_dark="1E3A6E", navy_deep="1E3A6E", navy_mid="2D3F7B",
    gold="C9952A", gold_light="DDB055",
    slide_bg="FFFFFF", alt_row="EEF1F8",
)
PALETTE_LPE = Palette(
    navy_dark="1B2B5E", navy_deep="1E3A6E", navy_mid="2D3F7B",
    gold="C9A84C", gold_light="E8C96A",
    slide_bg="FFFFFF", alt_row="EDF0F7",
)


# ─── Entities ──────────────────────────────────────────────────────────────

ENTITY_5E = EntityProfile(
    code="5E",
    legal_name="Five Elements Capital Pte. Ltd.",
    display_short="5E",
    source_bank="Barclays",
    source_account="72594433",
    default_signers=(
        Signer("Prepared by",     "Yopi Ivanda",   "l.ivedesign0@gmail.com"),
        Signer("Approved by",     "Kimin Tanoto",  "arjuna.putranto@gunungcapital.com"),
        Signer("Acknowledged by", "Fiona Tanoto",  ""),
    ),
    palette=PALETTE_5E,
    accounting=AccountingConventions(distribution_sign="minus"),
    funds=(
        Fund("MSA",       "MSA Venture Fund III L.P.",                          1_000_000, aliases=("msa", "venture fund iii")),
        Fund("Neuberger", "Neuberger Berman Private Equity",                    1_000_000, aliases=("neuberger berman",)),
        Fund("Lexington", "Lexington Capital Partners",                         5_000_000, aliases=("lexington capital",)),
        Fund("Colbeck",   "Colbeck Strategic Lending III FNT Feeder, LP",       5_000_000, aliases=("colbeck strategic", "colbeck sl iii")),
        Fund("PSG",       "PSG Europe",                                         5_000_000, aliases=("psg europe", "psg fund")),
    ),
    slide3_layout="calls_as_rows",
    email_accent_hex="C9A84C", email_header_hex="1B2B5E",
)

ENTITY_ATH = EntityProfile(
    code="ATH",
    legal_name="Athena Investments SPC",
    display_short="Athena",
    source_bank="DBS Singapore",
    source_account="072-110-8089",
    default_signers=(
        Signer("Prepared by", "Yopi Ivanda",  "l.ivedesign0@gmail.com"),
        Signer("Approved by", "Kimin Tanoto", "arjuna.putranto@gunungcapital.com"),
    ),
    palette=PALETTE_ATH,
    accounting=AccountingConventions(distribution_sign="parentheses", mgmt_fee_in_invested=False),
    funds=(
        Fund("BlueMark",      "BlueMark Practice Leadership Fund",                   500_000),
        Fund("Thrive",        "Thrive Capital",                                      250_000),
        Fund("Asia Heritage", "Asia Heritage",                                       250_000),
        Fund("Bonaccord",     "Bonaccord Capital Partners",                        5_000_000),
        Fund("TIFF DSF",      "TIFF Diversified Strategies Fund",                  2_000_000, aliases=("tiff diversified",)),
        Fund("TIFF QRT",      "TIFF QRT Management Fee",                           2_000_000, aliases=("tiff qrt", "qrt management"), excludes_from_remaining=True),
        Fund("CF CCO V",      "CF Private Equity Co-Investment Opportunities V, L.P.", 1_000_000, aliases=("cf cco", "co-investment opportunities v", "cco5", "cco v")),
    ),
    slide3_layout="funds_as_rows",
    email_accent_hex="C9952A", email_header_hex="1E3A6E",
)

ENTITY_LPE = EntityProfile(
    code="LPE",
    legal_name="Life Projects Eternals Pte. Ltd.",
    display_short="LPE",
    source_bank="BOS Singapore",
    source_account="1000106180-1",
    default_signers=(
        Signer("Prepared by", "Yopi Ivanda",  "l.ivedesign0@gmail.com"),
        Signer("Approved by", "Kimin Tanoto", "arjuna.putranto@gunungcapital.com"),
    ),
    palette=PALETTE_LPE,
    accounting=AccountingConventions(distribution_sign="minus", equalization_supported=True),
    funds=(
        Fund("Clearlake",   "Clearlake Capital Partners",                                       5_000_000),
        Fund("Galvanize",   "Galvanize Climate Solutions",                                      1_000_000),
        Fund("Thoma Bravo", "Thoma Bravo",                                                      5_000_000),
        Fund("CA Select",   "CA Select Co-Investments 2024 (Cayman Feeder), LP",                1_000_000, aliases=("ca select", "cambridge associates select")),
    ),
    slide3_layout="calls_as_rows_with_total",
    email_accent_hex="C9A84C", email_header_hex="1B2B5E",
)


ENTITY_PROFILES = {"5E": ENTITY_5E, "ATH": ENTITY_ATH, "LPE": ENTITY_LPE}


def detect_entity_from_lp_name(lp_name: str) -> Optional[str]:
    if not lp_name:
        return None
    s = lp_name.lower()
    if "five elements" in s or s.strip() == "5e": return "5E"
    if "athena" in s: return "ATH"
    if "life projects eternals" in s or "lpe" in s: return "LPE"
    return None


def detect_fund_in_profile(fund_name_from_pdf: str, profile: EntityProfile) -> Optional[Fund]:
    if not fund_name_from_pdf:
        return None
    s = fund_name_from_pdf.lower()
    for f in profile.funds:
        if f.short.lower() in s or s in f.short.lower(): return f
        if f.full.lower() in s or s in f.full.lower()[:30]: return f
        for alias in f.aliases:
            if alias.lower() in s: return f
    return None


def resolve(payload: dict) -> EntityProfile:
    code = (payload.get("lp_entity") or "").upper().strip()
    if code not in ENTITY_PROFILES:
        code = detect_entity_from_lp_name(payload.get("lp_name", "")) or ""
    if code not in ENTITY_PROFILES:
        raise ValueError(
            f"Cannot resolve LP entity. lp_entity={payload.get('lp_entity')!r}, "
            f"lp_name={payload.get('lp_name')!r}. Expected one of: {list(ENTITY_PROFILES.keys())}"
        )
    return ENTITY_PROFILES[code]


def _to_float(x) -> float:
    if x is None or x == "" or x == "—":
        return 0.0
    s = str(x).replace("$", "").replace(",", "").replace("(", "-").replace(")", "").strip()
    try: return float(s)
    except ValueError: return 0.0


def reconcile_call_breakdown(data: dict, profile: EntityProfile) -> Optional[str]:
    cb = data.get("call_breakdown") or {}
    inv  = _to_float(cb.get("investments"))
    mgmt = _to_float(cb.get("management_fee"))
    eq   = _to_float(cb.get("equalization_interest"))
    total = _to_float(data.get("amount_due"))
    if inv == 0 and mgmt == 0 and eq == 0:
        return None
    if eq != 0 and not profile.accounting.equalization_supported:
        return (f"{profile.code}: equalization_interest={eq} but entity does not "
                f"support equalization (per LPA). Strip the field or review the source PDF.")
    summed = inv + mgmt + eq
    drift = abs(summed - total)
    if drift > profile.accounting.reconcile_tolerance:
        return (f"{profile.code}: line items ({inv:.2f}+{mgmt:.2f}+{eq:.2f}={summed:.2f}) "
                f"do not match amount_due ({total:.2f}). Drift={drift:.2f}.")
    return None
