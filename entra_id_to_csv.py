#! /usr/bin/env python

import argparse
import csv
import json
import pathlib
import sys

import requests

API_PREFIX = "https://graph.microsoft.com/v1.0"
fieldnames = [
    "accountEnabled",
    "createdDateTime",
    "creationType",
    "displayName",
    "employeeId",
    "externalUserState",
    "givenName",
    "id",
    "lastPasswordChangeDateTime",
    "onPremisesImmutableId",
    "onPremisesLastSyncDateTime",
    "onPremisesSyncEnabled",
    "preferredLanguage",
    # "signInActivity",
    "surname",
    "userPrincipalName",
    "userType",
]


def main(args):
    """
    Main program entry point.
    """
    credentials = json.load(args.credentials_file)
    access_token = get_entra_id_authorization_token(credentials, args.domain)
    print(f"Access token: {access_token}")
    path = pathlib.Path(args.file).expanduser()
    with open(path, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames)
        writer.writeheader()
        for entry in get_service_users(access_token):
            writer.writerow(entry)


def get_entra_id_authorization_token(credentials, domain):
    """
    Get Entra ID authorization token.
    """
    auth_url = f"https://login.microsoftonline.com/{domain}/oauth2/token"
    client_id = credentials["client_id"]
    client_secret = credentials["client_secret"]
    headers = {
        "Accept": "application/json",
    }
    data = {
        "grant_type": "client_credentials",
        "client_id": client_id,
        "client_secret": client_secret,
        "resource": "https://graph.microsoft.com/",
    }
    response = requests.post(auth_url, headers=headers, data=data)
    doc = response.json()
    if response.status_code == 200:
        access_token = doc.get("access_token")
        if access_token is None:
            print(
                f"Unable to retrieve access token. Response was: {doc}", file=sys.stderr
            )
            raise Exception("Unable to authenticate.")
    else:
        message = (
            f"API token request returned HTTP status {response.status_code}."
            f"  Response body: {doc}"
        )
        print(message, file=sys.stderr)
        raise Exception(message)
    return access_token


def get_service_users(access_token):
    """
    Generator produces users from API.
    If active == True, only active users are returned.
    """
    g = page_results(
        api_list_service_users, items_key="value", access_token=access_token
    )
    for user in g:
        yield user


def api_list_service_users(access_token, next_page=None):
    """
    API call to get a page of users.
    If `next_page` is not None, use that URL.
    """
    params = None
    if next_page is None:
        url = f"{API_PREFIX}/users"
        params = {"$select": ",".join(fieldnames)}
    else:
        url = next_page
    headers = {"Authorization": f"Bearer {access_token}"}
    print(f"url: {url}", file=sys.stderr)
    print(f"headers: {headers}", file=sys.stderr)
    print(f"params: {params}", file=sys.stderr)
    response = requests.get(url, headers=headers, params=params)
    if response.status_code == 200:
        return response.json()
    else:
        print(
            f"HTTP status {response.status_code} "
            f"when calling list-users API: {response.json()}",
            file=sys.stderr,
        )
        raise Exception("API failure.")


def page_results(func, items_key=None, **kwargs):
    """
    Generator pages API results.
    """
    page_token = None
    page_count = 0
    while True:
        results = func(**kwargs)
        page_count += 1
        print(f"Page count: {page_count}", file=sys.stderr)
        if items_key is None:
            kind = results["kind"]
            items_key = kind.split("#")[-1]
        try:
            items = results[items_key]
        except KeyError:
            if page_count > 0:
                break
            else:
                print(f"Could not find key '{items_key}' in {results}", file=sys.stderr)
                raise
        for item in items:
            yield item
        page_token = results.get("@odata.nextLink")
        if not page_token:
            break
        kwargs["next_page"] = page_token


if __name__ == "__main__":
    parser = argparse.ArgumentParser("Download Entra ID users to a CSV file.")
    parser.add_argument("file", action="store", help="Write CSV data to FILE.")
    parser.add_argument(
        "credentials_file",
        type=argparse.FileType("r"),
        action="store",
        help="JSON file containing OIDC credentials.",
    )
    parser.add_argument(
        "domain", action="store", help="The domain of the Entra ID tennant."
    )
    args = parser.parse_args()
    main(args)
