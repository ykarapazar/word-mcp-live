"""Default configuration values, overridable via environment variables."""

import os

DEFAULT_AUTHOR = os.environ.get("MCP_AUTHOR", "Author")
DEFAULT_INITIALS = os.environ.get("MCP_AUTHOR_INITIALS", "")
# comments and replies can carry their own author, distinct from tracked changes
DEFAULT_COMMENT_AUTHOR = os.environ.get("MCP_COMMENT_AUTHOR", DEFAULT_AUTHOR)
DEFAULT_COMMENT_INITIALS = os.environ.get("MCP_COMMENT_INITIALS", DEFAULT_INITIALS)
