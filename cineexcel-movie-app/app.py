"""Entry point for the CineExcel movie web app.

Run locally with:
    python app.py

Then open http://127.0.0.1:5000 in a browser.
"""

import os

from cineexcel import create_app

app = create_app()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    debug = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(host="127.0.0.1", port=port, debug=debug, threaded=True)
