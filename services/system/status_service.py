"""What the app is doing right now ("Reading...", "Translating..."), for whatever shows it. No Qt/UI code here:
the work marks itself with working() and callers ask current(). Safe to use from any thread."""
import contextlib
import threading

_lock = threading.Lock()
# What is being done, oldest first (reads in different areas can overlap).
_active: list[str] = []


@contextlib.contextmanager
def working(label: str):
    """Marks `label` as what's being done until the with-block ends, however it ends."""
    with _lock:
        _active.append(label)
    try:
        yield
    finally:
        with _lock:
            _active.remove(label)


def current() -> str:
    """The latest thing that began and hasn't ended, or "" when nothing is going on."""
    with _lock:
        return _active[-1] if _active else ""
