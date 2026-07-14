"""
api_client.py — Thin wrapper around the ClinicalTrials.gov API v2.

Endpoint used: GET /api/v2/studies/{nctId}
Returns the full study JSON (protocolSection + resultsSection if available).
"""

from __future__ import annotations
import logging
import time
from typing import Optional

import requests

BASE_URL = "https://clinicaltrials.gov/api/v2"
TIMEOUT = 30          # seconds per request
MAX_RETRIES = 5
BACKOFF_BASE = 2.0    # seconds; doubles on each retry

logger = logging.getLogger(__name__)


class APIError(Exception):
    """Raised when a study cannot be fetched after all retries."""


class ClinicalTrialsClient:
    """
    Client for the ClinicalTrials.gov REST API v2.

    Parameters
    ----------
    delay : float
        Minimum seconds to wait between consecutive requests.
    """

    def __init__(self, delay: float = 0.6) -> None:
        self.delay = delay
        self.session = requests.Session()
        self.session.headers.update({
            "Accept": "application/json",
            "User-Agent": "clinicaltrials-extractor/1.0 (research tool)",
        })
        self._last_request_time: float = 0.0

    # ------------------------------------------------------------------
    # Public methods
    # ------------------------------------------------------------------

    def fetch_study(self, nct_id: str) -> dict:
        """
        Fetch the complete record for a single NCT ID.

        Returns the parsed JSON dict on success.
        Raises APIError if the study cannot be fetched after retries.
        """
        url = f"{BASE_URL}/studies/{nct_id.strip()}"
        return self._get_with_retry(url, nct_id)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _throttle(self) -> None:
        """Ensure at least `self.delay` seconds between outgoing requests."""
        elapsed = time.monotonic() - self._last_request_time
        if elapsed < self.delay:
            time.sleep(self.delay - elapsed)

    def _get_with_retry(self, url: str, nct_id: str) -> dict:
        for attempt in range(1, MAX_RETRIES + 1):
            self._throttle()
            try:
                logger.debug("GET %s (attempt %d)", url, attempt)
                response = self.session.get(url, timeout=TIMEOUT)
                self._last_request_time = time.monotonic()

                if response.status_code == 200:
                    return response.json()

                if response.status_code == 404:
                    raise APIError(
                        f"{nct_id}: Not found (HTTP 404). "
                        "Check that the NCT ID is correct."
                    )

                if response.status_code == 429:
                    wait = BACKOFF_BASE ** attempt
                    logger.warning(
                        "%s: Rate limited (HTTP 429). Waiting %.0fs before retry %d/%d.",
                        nct_id, wait, attempt, MAX_RETRIES,
                    )
                    time.sleep(wait)
                    continue

                if response.status_code >= 500:
                    wait = BACKOFF_BASE ** attempt
                    logger.warning(
                        "%s: Server error HTTP %d. Waiting %.0fs before retry %d/%d.",
                        nct_id, response.status_code, wait, attempt, MAX_RETRIES,
                    )
                    time.sleep(wait)
                    continue

                # Other 4xx — don't retry
                raise APIError(
                    f"{nct_id}: Unexpected HTTP {response.status_code}. "
                    f"Body: {response.text[:200]}"
                )

            except requests.exceptions.Timeout:
                logger.warning("%s: Request timed out (attempt %d/%d).", nct_id, attempt, MAX_RETRIES)
                time.sleep(BACKOFF_BASE ** attempt)

            except requests.exceptions.ConnectionError as exc:
                logger.warning("%s: Connection error (attempt %d/%d): %s", nct_id, attempt, MAX_RETRIES, exc)
                time.sleep(BACKOFF_BASE ** attempt)

        raise APIError(
            f"{nct_id}: Failed to fetch after {MAX_RETRIES} attempts."
        )
