"""The format of docs/extending.md, a text file with tides, taken from that page."""

import re
from pathlib import Path

PAGE = Path(__file__).parent.parent / "docs" / "extending.md"


def blocks(page=PAGE):
    """The Python examples of a page, in order."""
    return re.findall(r"^```python\n(.*?)^```$", page.read_text("utf-8"), re.S | re.M)


def example(word):
    """The one example with this word in it."""
    (found,) = [block for block in blocks() if word in block]
    return found
