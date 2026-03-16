"""
Centralized configuration loader for the Notice Generation application.

Reads a secrets.local.env file that contains:
  - Standard KEY=VALUE environment variable lines
  - An INI-style [credentials] section with username=password pairs

Docker -e environment variables ALWAYS take precedence over file values.
If the secrets file does not exist, the loader logs a warning and proceeds
(all values must then come from the environment).
"""

import os
import hashlib
import logging
from pathlib import Path
from typing import Dict, Optional, Tuple

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# CONFIGURABLE PATH -- set this to the absolute path of your secrets file.
# Update this constant to match your local or deployment environment.
# For Docker deployments, secrets are injected via -e flags instead.
# ---------------------------------------------------------------------------
SECRETS_FILE_PATH: str = r"/Users/sharayu/CodeLab/Python Codes/secret.local.env"


def load_secrets(
    file_path: Optional[str] = None,
) -> Tuple[Dict[str, str], Dict[str, str]]:
    """
    Parse the secrets file and load env vars into os.environ.

    The file format supports:
      - Standard KEY=VALUE lines (with or without quotes)
      - Comment lines starting with #
      - An INI-style [credentials] section for Streamlit login credentials

    Environment variables already set (e.g., from Docker -e flags) are
    NEVER overridden by file values.

    Parameters
    ----------
    file_path : str | None
        Override for SECRETS_FILE_PATH. Falls back to the module constant.

    Returns
    -------
    (env_vars, credentials)
        env_vars    -- dict of KEY: VALUE parsed from the file (excluding [credentials])
        credentials -- dict of username: sha256_hashed_password from [credentials] section
    """
    path = file_path or SECRETS_FILE_PATH
    env_vars: Dict[str, str] = {}
    credentials: Dict[str, str] = {}

    if not Path(path).is_file():
        logger.warning(
            "Secrets file not found at %s -- relying on environment variables.",
            path,
        )
        return env_vars, credentials

    in_credentials_section = False

    with open(path, "r", encoding="utf-8") as fh:
        for raw_line in fh:
            line = raw_line.strip()

            # Skip blank lines and comments
            if not line or line.startswith("#"):
                continue

            # Detect [credentials] section header
            if line.lower() == "[credentials]":
                in_credentials_section = True
                continue

            # Detect any other section header (future-proofing)
            if line.startswith("[") and line.endswith("]"):
                in_credentials_section = False
                continue

            # Must contain '=' to be a valid line
            if "=" not in line:
                continue

            key, _, value = line.partition("=")
            key = key.strip()
            value = value.strip()

            # Strip surrounding quotes (single or double)
            if len(value) >= 2 and value[0] == value[-1] and value[0] in ('"', "'"):
                value = value[1:-1]

            if in_credentials_section:
                # Hash the plain-text password at runtime with SHA256
                hashed = hashlib.sha256(value.encode()).hexdigest()
                credentials[key] = hashed
            else:
                env_vars[key] = value
                # Load into os.environ ONLY if not already set
                # (Docker -e flags are already in os.environ and take precedence)
                if key not in os.environ:
                    os.environ[key] = value

    logger.info(
        "Loaded %d env vars and %d credential entries from %s",
        len(env_vars),
        len(credentials),
        path,
    )
    return env_vars, credentials


# ---------------------------------------------------------------------------
# Module-level convenience: call once at import time.
# Other modules can import `credentials` directly:
#   from notice_generation.config import credentials
# ---------------------------------------------------------------------------
_env_vars, credentials = load_secrets()
