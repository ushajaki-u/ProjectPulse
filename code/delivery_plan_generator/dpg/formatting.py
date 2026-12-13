"""Small color helpers shared by renderers."""
def _rgb(hex_color: str):
    return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))


def lighten_hex(hex_color: str, amount: float = 0.65) -> str:
    """Blend a six-character RGB hex color toward white by amount (0..1)."""
    amount = max(0.0, min(1.0, amount))
    channels = _rgb(hex_color)
    return "".join(f"{round(c + (255-c)*amount):02X}" for c in channels)

