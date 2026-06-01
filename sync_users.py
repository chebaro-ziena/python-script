import os
import time
import logging
import requests
import psycopg2

from dotenv import load_dotenv
from requests.exceptions import RequestException


load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

DB_HOST = os.getenv("DB_HOST")
DB_PORT = os.getenv("DB_PORT")
DB_NAME = os.getenv("DB_NAME")
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")

DELTA_FILE = "delta_link.txt"


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)

logger = logging.getLogger(__name__)


def get_access_token():

    url = (
        f"https://login.microsoftonline.com/"
        f"{TENANT_ID}/oauth2/v2.0/token"
    )

    payload = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials"
    }

    response = requests.post(url, data=payload)

    response.raise_for_status()

    return response.json()["access_token"]


def request_with_retry(
    method,
    url,
    headers=None,
    retries=5
):

    backoff = 2

    for attempt in range(retries):

        try:

            response = requests.request(
                method,
                url,
                headers=headers,
                timeout=30
            )

            # RATE LIMIT
            if response.status_code == 429:

                retry_after = int(
                    response.headers.get(
                        "Retry-After",
                        backoff
                    )
                )

                logger.warning(
                    f"Rate limited. Retrying in "
                    f"{retry_after} seconds..."
                )

                time.sleep(retry_after)

                continue

            response.raise_for_status()

            return response

        except RequestException as e:

            logger.warning(
                f"Network/API error: {str(e)}"
            )

            if attempt < retries - 1:

                logger.info(
                    f"Retrying in {backoff} seconds..."
                )

                time.sleep(backoff)

                backoff *= 2

            else:

                raise


def load_delta_link():

    if os.path.exists(DELTA_FILE):

        with open(DELTA_FILE, "r") as f:

            return f.read().strip()

    return None


def save_delta_link(link):

    with open(DELTA_FILE, "w") as f:

        f.write(link)


def fetch_users(token):

    headers = {
        "Authorization": f"Bearer {token}"
    }

    delta_link = load_delta_link()

    if delta_link:

        logger.info("Using delta sync")

        url = delta_link

    else:

        logger.info("Initial full sync")

        url = (
            "https://graph.microsoft.com/v1.0/users/delta"
            "?$select=id,displayName,mail,userPrincipalName"
        )

    users = []

    while url:

        # logger.info(f"Fetching: {url}")

        response = request_with_retry(
            "GET",
            url,
            headers=headers
        )

        data = response.json()

        users.extend(data.get("value", []))

        # PAGINATION
        url = data.get("@odata.nextLink")

        # FINAL DELTA TOKEN
        delta = data.get("@odata.deltaLink")

        if delta:

            save_delta_link(delta)

            logger.info("Delta link updated")

    return users


def get_db_connection():

    return psycopg2.connect(
        host=DB_HOST,
        port=DB_PORT,
        dbname=DB_NAME,
        user=DB_USER,
        password=DB_PASSWORD
    )


def sync_users(users):

    conn = get_db_connection()

    cur = conn.cursor()

    synced = 0

    for user in users:

        email = (
            user.get("mail")
            or user.get("userPrincipalName")
        )

        name = user.get("displayName")

        microsoft_id = user.get("id")

        if not email:
            continue

        cur.execute("""
            INSERT INTO users (
                microsoft_id,
                email,
                name
            )
            VALUES (%s, %s, %s)

            ON CONFLICT (email)
            DO UPDATE SET
                name = EXCLUDED.name,
                microsoft_id = EXCLUDED.microsoft_id
        """, (
            microsoft_id,
            email,
            name
        ))

        synced += 1

    conn.commit()

    cur.close()

    conn.close()

    logger.info(f"Synced {synced} users")


def main():

    logger.info(
        "Starting Microsoft Graph sync..."
    )

    try:

        token = get_access_token()

        logger.info("Access token acquired")

        users = fetch_users(token)

        logger.info(
            f"Fetched {len(users)} changed users"
        )

        sync_users(users)

        logger.info(
            "Sync completed successfully"
        )

    except Exception as e:

        logger.exception(
            f"SYNC FAILED: {str(e)}"
        )

if __name__ == "__main__":
    main()