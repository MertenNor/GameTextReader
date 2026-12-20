"""Shows text with some parts highlighted, as HTML for a rich-text label."""
import html

from services.automation.text_replacement_service import ReplacedText


def highlighted_html(replaced: ReplacedText, color: str) -> str:
    """replaced.text as HTML, with its replaced parts on a color background."""
    parts = []
    position = 0
    for start, end in replaced.spans:
        parts.append(html.escape(replaced.text[position:start]))
        parts.append(f'<span style="background-color: {color};">{html.escape(replaced.text[start:end])}</span>')
        position = end
    parts.append(html.escape(replaced.text[position:]))
    return "".join(parts)
