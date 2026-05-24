"""
DocuForge — Microsoft Authentication (PKCE / MSAL)
Validates Microsoft ID tokens and extracts user profile.
"""

import os
import requests
from functools import lru_cache
from jose import jwt, JWTError
from fastapi import HTTPException, Security
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials

TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")

JWKS_URL   = f"https://login.microsoftonline.com/{TENANT_ID}/discovery/v2.0/keys"
ISSUER_V2  = f"https://login.microsoftonline.com/{TENANT_ID}/v2.0"

security = HTTPBearer()


@lru_cache(maxsize=1)
def _get_jwks():
    """Fetch Microsoft's public keys (cached)."""
    resp = requests.get(JWKS_URL, timeout=10)
    resp.raise_for_status()
    return resp.json()


def validate_ms_token(token: str) -> dict:
    """
    Validate a Microsoft ID token and return the decoded claims.
    Claims include: name, email, preferred_username, oid (user id)
    """
    try:
        jwks = _get_jwks()
        # Get unverified header to find the right key
        header = jwt.get_unverified_header(token)
        # Find matching key
        key = next(
            (k for k in jwks["keys"] if k["kid"] == header["kid"]),
            None
        )
        if not key:
            raise HTTPException(status_code=401, detail="Invalid token key")

        claims = jwt.decode(
            token,
            key,
            algorithms=["RS256"],
            audience=CLIENT_ID,
            issuer=ISSUER_V2,
            options={"verify_exp": True},
        )
        return claims
    except JWTError as e:
        raise HTTPException(status_code=401, detail=f"Token validation failed: {str(e)}")
    except Exception as e:
        raise HTTPException(status_code=401, detail=f"Auth error: {str(e)}")


def get_current_user(
    credentials: HTTPAuthorizationCredentials = Security(security)
) -> dict:
    """
    FastAPI dependency — validates the Bearer token and returns user info.

    Returns dict with:
      - name: full name from Microsoft account
      - email: email address
      - user_id: Azure object ID (unique per user)
    """
    token  = credentials.credentials
    claims = validate_ms_token(token)

    return {
        "name":    claims.get("name", claims.get("preferred_username", "Unknown")),
        "email":   claims.get("preferred_username", claims.get("email", "")),
        "user_id": claims.get("oid", ""),
    }