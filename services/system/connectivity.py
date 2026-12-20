"""Whether the computer is connected to the internet. No Qt/UI code here: is_connected() answers from the last
look, and check() looks again (it can take a couple of seconds when there is no connection, so call it from a
background thread)."""
import socket

# Well-known addresses that answer on the web port. Any one answering means there is a connection.
_ADDRESSES = (("1.1.1.1", 443), ("8.8.8.8", 443), ("9.9.9.9", 443))
_TIMEOUT_SECONDS = 1.5

_connected = True


def is_connected() -> bool:
    """The answer of the last check() (connected until a check says otherwise)."""
    return _connected


def check() -> bool:
    """Looks now. Returns whether there is a connection."""
    global _connected
    found = False  # The shared answer is only changed at the end: while this looks, is_connected() keeps saying what it said.
    for address in _ADDRESSES:
        try:
            with socket.create_connection(address, timeout=_TIMEOUT_SECONDS):
                found = True
                break
        except OSError:
            continue
    _connected = found
    return found
