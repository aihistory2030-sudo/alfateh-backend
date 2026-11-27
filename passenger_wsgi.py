import os
import sys

# Ensure backend directory is on sys.path
APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

from a2wsgi import ASGIMiddleware
from main import app as fastapi_app

_wsgi_app = ASGIMiddleware(fastapi_app)


def application(environ, start_response):
    """
    cPanel / CloudLinux Passenger WSGI entrypoint for منصة الفاتح.
    Supports both mounting at `/api` (alfateh.iiwjhsai.org/api) and root (`api.iiwjhsai.org`).
    """
    script_name = environ.get("SCRIPT_NAME", "")
    path_info = environ.get("PATH_INFO", "")
    if script_name.rstrip("/").endswith("/api") and not path_info.startswith("/api"):
        environ = dict(environ)
        environ["SCRIPT_NAME"] = script_name.rstrip("/")[:-4]
        environ["PATH_INFO"] = "/api" + (path_info if path_info.startswith("/") else "/" + path_info)
    return _wsgi_app(environ, start_response)
