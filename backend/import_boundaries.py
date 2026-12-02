"""Download and privately import the pinned UBOS 2024 census boundaries."""
from __future__ import annotations

import urllib.request

from admin_boundaries import UGANDA_BOUNDARY_ARCHIVE_URL
import app


def main():
    request = urllib.request.Request(
        UGANDA_BOUNDARY_ARCHIVE_URL,
        headers={"User-Agent": "StatGate Uganda census-boundary importer/1.0"},
    )
    with urllib.request.urlopen(request, timeout=120) as response:
        if response.status != 200:
            raise RuntimeError(f"Boundary download returned HTTP {response.status}.")
        source_bytes = response.read()
    app.init_db()
    result = app.import_uganda_census_boundaries(source_bytes)
    print(
        f"UBOS 2024 census boundaries stored in the private reference schema "
        f"({sum(result['layer_counts'].values()):,} features; "
        f"already imported: {result['already_imported']})."
    )


if __name__ == "__main__":
    main()
