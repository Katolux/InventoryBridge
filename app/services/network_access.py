import base64
import ipaddress
import socket
from io import BytesIO

import qrcode


def build_tablet_connection(port: int = 5000) -> dict[str, str | None]:
    lan_ip = detect_lan_ip()
    if not lan_ip:
        return {"url": None, "qr_data_uri": None}

    url = f"http://{lan_ip}:{port}"
    qr = qrcode.QRCode(version=None, box_size=5, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    image = qr.make_image(fill_color="black", back_color="white")
    buffer = BytesIO()
    image.save(buffer, format="PNG")
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return {"url": url, "qr_data_uri": f"data:image/png;base64,{encoded}"}


def detect_lan_ip() -> str | None:
    candidates: list[str] = []

    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as connection:
            connection.connect(("8.8.8.8", 80))
            candidates.append(connection.getsockname()[0])
    except OSError:
        pass

    try:
        hostname = socket.gethostname()
        candidates.extend(
            address[4][0]
            for address in socket.getaddrinfo(hostname, None, socket.AF_INET, socket.SOCK_DGRAM)
        )
    except OSError:
        pass

    for candidate in dict.fromkeys(candidates):
        try:
            address = ipaddress.ip_address(candidate)
        except ValueError:
            continue
        if address.is_private and not address.is_loopback and not address.is_link_local:
            return candidate
    return None
