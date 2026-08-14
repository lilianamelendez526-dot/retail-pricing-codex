from __future__ import annotations


FMCG_NET_MARGIN_FLOOR_MODE_ENABLED = "enabled"
FMCG_NET_MARGIN_FLOOR_MODE_DISABLED = "disabled"
DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE = FMCG_NET_MARGIN_FLOOR_MODE_ENABLED

FMCG_NET_MARGIN_FLOOR_MODE_LABELS = {
    FMCG_NET_MARGIN_FLOOR_MODE_ENABLED: "净利率兜底版",
    FMCG_NET_MARGIN_FLOOR_MODE_DISABLED: "净利率不兜底版",
}


def normalize_fmcg_net_margin_floor_mode(value: object) -> str:
    if isinstance(value, bool):
        return (
            FMCG_NET_MARGIN_FLOOR_MODE_ENABLED
            if value
            else FMCG_NET_MARGIN_FLOOR_MODE_DISABLED
        )
    mode = str(value or DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE).strip().lower()
    aliases = {
        "true": FMCG_NET_MARGIN_FLOOR_MODE_ENABLED,
        "1": FMCG_NET_MARGIN_FLOOR_MODE_ENABLED,
        "兜底": FMCG_NET_MARGIN_FLOOR_MODE_ENABLED,
        "false": FMCG_NET_MARGIN_FLOOR_MODE_DISABLED,
        "0": FMCG_NET_MARGIN_FLOOR_MODE_DISABLED,
        "不兜底": FMCG_NET_MARGIN_FLOOR_MODE_DISABLED,
    }
    mode = aliases.get(mode, mode)
    if mode not in FMCG_NET_MARGIN_FLOOR_MODE_LABELS:
        raise ValueError("净利率版本只能选择兜底版或不兜底版")
    return mode


def fmcg_net_margin_floor_enabled(value: object) -> bool:
    return (
        normalize_fmcg_net_margin_floor_mode(value)
        == FMCG_NET_MARGIN_FLOOR_MODE_ENABLED
    )


def fmcg_net_margin_floor_label(value: object) -> str:
    return FMCG_NET_MARGIN_FLOOR_MODE_LABELS[
        normalize_fmcg_net_margin_floor_mode(value)
    ]
