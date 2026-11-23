from pathlib import Path
from tempfile import TemporaryDirectory

import pytest


@pytest.fixture
def tmp_path():
    # Do not share pytest's user-wide Windows junction across concurrent repos.
    with TemporaryDirectory(prefix="md2docx-test-") as directory:
        yield Path(directory)
