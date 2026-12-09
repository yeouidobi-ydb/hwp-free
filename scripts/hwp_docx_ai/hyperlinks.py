"""Normalize external relationship targets before placing them in an OPC package."""
from ipaddress import IPv6Address
import re
from urllib.parse import quote, urlsplit, urlunsplit


def command_target(command):
    value=re.match(r"(?:\\.|[^;])*",command).group()
    return re.sub(r"\\([;:\\])",r"\1",value)


def external_uri(target):
    target = target.strip()
    if not target or re.search(r"[\x00-\x1f\x7f\\]", target):
        return None
    try:
        parts = urlsplit(target)
        scheme = parts.scheme
        if not re.fullmatch(r"[a-z][a-z0-9+.-]*", scheme):
            return None
        authority = parts.netloc
        if authority or scheme in {"http", "https", "ftp", "ftps", "ws", "wss", "gopher", "nntp",
                                   "telnet", "ldap", "net.tcp", "net.pipe"}:
            # A parenthesized Korean editorial annotation attached to a bare
            # domain is neither a host label nor part of the URL's path.
            annotated = re.fullmatch(r"([A-Za-z0-9.-]+\.[A-Za-z]{2,})(?:\([가-힣][^()]*)", authority)
            if annotated and not any((parts.path, parts.query, parts.fragment)):
                authority = annotated[1]
                parts = parts._replace(netloc=authority)
            host = parts.hostname
            if not host or authority.endswith(":"):
                return None
            if ":" in host:
                if not re.fullmatch(r"\[[^\]]+\](?::[0-9]+)?",authority.rsplit("@",1)[-1]):
                    return None
                host = "[" + str(IPv6Address(host)) + "]"
            else:
                host = host.encode("idna").decode("ascii")
                labels = host.rstrip(".").split(".")
                if len(host.rstrip(".")) > 253 or not all(
                    re.fullmatch(r"[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?", label) for label in labels
                ):
                    return None
            port = parts.port  # Validates the range and numeric syntax.
            user, sep, _ = authority.rpartition("@")
            if (sep and scheme in {"file", "net.tcp", "net.pipe"}) or (
                port is not None and scheme in {"file", "net.pipe"}
            ):
                return None
            authority = (quote(user, safe=":%") + sep if sep else "") + host
            if port is not None:
                authority += f":{port}"
        elif scheme=="file":
            if re.match(r"^[A-Za-z]:/",parts.path):
                parts=parts._replace(path="/"+parts.path)
            elif not parts.path.startswith("/"):
                return None
        elif not parts.path and not (scheme=="mailto" and parts.query):
            return None
        elif scheme == "mailto":
            # A literal colon outside a domain literal may be interpreted as
            # an invalid port by System.Uri. RFC 6068 permits encoded colons.
            for recipient in parts.path.split(","):
                if ":" in recipient and not re.fullmatch(r"[^:@]*@\[[^\[\]]+\]", recipient):
                    return None
        def escaped(value, safe):
            return quote(re.sub(r"%(?![0-9A-Fa-f]{2})", "%25", value), safe=safe+"%")
        return urlunsplit((scheme, authority, escaped(parts.path, "/:@!$&'()*+,;=-._~"),
                           escaped(parts.query, "/?:@!$&'()*+,;=-._~"), escaped(parts.fragment, "/?:@!$&'()*+,;=-._~")))
    except (UnicodeError, ValueError):
        return None
