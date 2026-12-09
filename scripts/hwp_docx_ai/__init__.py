"""Convert HWP 5, HWPX and DOCX using container-based format detection."""
from .bundled_runtime import activate
activate()

# Python 3.12 reports invalid escapes in docstrings when olefile is imported
# without a bytecode cache. Limit the filter to this third-party import.
import warnings
with warnings.catch_warnings():
    warnings.filterwarnings("ignore",message="invalid escape sequence.*",category=SyntaxWarning)
    warnings.filterwarnings("ignore",category=DeprecationWarning,module=r"olefile(?:\.|$)")
    import olefile

from .ai_pack import convert, create_pack
from .verifier import verify

def convert_to_docx(input_path, output_path, *, accept_revisions=True, strict=False):
    return convert(input_path, output_path, accept_revisions=accept_revisions, strict=strict)


__all__ = ["convert_to_docx", "create_pack", "verify"]
