"""Pieces of rich text for pop-ups: bold key words and a bulleted list, with the words that come from outside (a voice's
name, say) escaped so they can't be taken for markup. Screen readers read the plain words, not the markup."""
import html


def bold(text: str) -> str:
    return f"<b>{html.escape(text)}</b>"


def bullets(items: list[str]) -> str:
    """One bullet for each item, even when there is only one."""
    return "<ul>" + "".join(f"<li>{html.escape(item)}</li>" for item in items) + "</ul>"
