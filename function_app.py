import azure.functions as func
import logging
import base64
import pandas as pd
from io import BytesIO
import requests
import os
import time
import re
import secrets
import string
import json


GROUP_PRODUKCJA_ALL = os.environ['GROUP_PRODUKCJA_ALL']
GROUP_COMPANY = os.environ['GROUP_COMPANY']
GROUP_PRODUKCJA_ALL_DISABLED = os.environ['GROUP_PRODUKCJA_ALL_DISABLED']


app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

@app.route(route="http_trigger")
def http_trigger(req: func.HttpRequest) -> func.HttpResponse:
    attachments = parse_request(req)
    if not attachments:
        return func.HttpResponse("Invalid JSON", status_code=400)

    xlsx_bytes = get_xlsx_bytes(attachments)
    if not xlsx_bytes:
        return func.HttpResponse("XLSX file not found", status_code=400)

    try:
        employees_new_data = parse_xlsx(xlsx_bytes)
    except ValueError as ve:
        return func.HttpResponse(str(ve), status_code=400)
    except RuntimeError as re:
        logging.error(str(re))
        return func.HttpResponse("Error processing XLSX", status_code=500)
    
    try:
        token = get_access_token()
    except Exception as e:
        logging.error(f"Unhandled error: {e}")
        return func.HttpResponse("Internal error", status_code=500)
    
    hired_result = process_hired(token, employees_new_data["hired"])
    fired_result = process_fired(token, employees_new_data["fired"])
    moved_result = reassign_disabled_users_from_group(token, GROUP_PRODUKCJA_ALL, GROUP_PRODUKCJA_ALL_DISABLED)

    return func.HttpResponse(
                json.dumps({
                    "hired": hired_result,
                    "fired": fired_result,
                    "moved_disabled_users": moved_result
                }),
                status_code=200,
                mimetype="application/json"
            )


def parse_request(req: func.HttpRequest):
    try:
        req_body = req.get_json()
    except ValueError:
        logging.warning("Invalid JSON received")
        return None
    
    return req_body.get("attachments", [])


def get_xlsx_bytes(attachments):
    xlsx_bytes = None

    for attachment in attachments:
        name = attachment.get("name")

        if name.lower().endswith(".xlsx"):
            xlsx_bytes = base64.b64decode(attachment.get("contentBytes"))
            logging.info(f"XLSX file detected: {name} ({len(xlsx_bytes)} bytes)")
            return xlsx_bytes
    
    logging.warning("No XLSX attachments found")
    return None


def parse_xlsx(xlsx_bytes):
    xlsx_io = BytesIO(xlsx_bytes)
    try:
        excel_file = pd.ExcelFile(xlsx_io)
        sheet_names = excel_file.sheet_names

        if len(sheet_names) != 2:
            raise ValueError(f"XLSX invalid: expected 2 sheets, got {len(sheet_names)}")
    except Exception as e:
        raise RuntimeError(f"Cannot read XLSX: {e}")
    
    hired_df = pd.read_excel(excel_file, sheet_name=sheet_names[0])
    fired_df = pd.read_excel(excel_file, sheet_name=sheet_names[1])

    hired_df = hired_df.drop(columns=hired_df.columns[0])
    fired_df = fired_df.drop(columns=fired_df.columns[0])

    for df in [hired_df, fired_df]:
        if "Nr teczki" in df.columns:
            df["Nr teczki"] = df["Nr teczki"].astype(str)

        if "Imię" in df.columns:
            df["Imię"] = df["Imię"].apply(normalize_name_case)

        if "Nazwisko" in df.columns:
            df["Nazwisko"] = df["Nazwisko"].apply(normalize_name_case)

    hired = hired_df.to_dict(orient="records")
    fired = fired_df.to_dict(orient="records")

    return {"hired": hired, "fired": fired}


def normalize_name_case(text: str) -> str:
    if not isinstance(text, str):
        return text

    text = text.strip().lower()

    return re.sub(r"(^|-|\s)([a-z])", lambda m: m.group(1) + m.group(2).upper(), text)


def get_access_token():
    TENANT_ID = os.environ['TENANT_ID']
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"

    data = {
        "client_id": os.environ["CLIENT_ID"],
        "client_secret": os.environ["CLIENT_SECRET"],
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials"
    }

    response = request_with_retry("POST", url, data=data)
    return response.json()["access_token"]


def request_with_retry(method, url, **kwargs):
    max_retries = 5
    backoff = 1 # sec

    for attempt in range(max_retries):
        try:
            response = requests.request(method, url, **kwargs)

            if response.status_code < 400:
                return response

            if response.status_code in (429, 500, 502, 503, 504):
                retry_after = response.headers.get("Retry-After")

                if retry_after:
                    wait = int(retry_after)
                else:
                    wait = backoff

                logging.warning(
                    f"Retry {attempt+1}/{max_retries} after {wait}s "
                    f"(status={response.status_code})"
                )

                time.sleep(wait)
                backoff *= 2
                continue

            response.raise_for_status()

        except requests.RequestException as e:
            logging.warning(f"Request failed: {e}, retrying...")
            time.sleep(backoff)
            backoff *= 2

    raise Exception("Max retries exceeded")


def process_hired(token, hired):
    results = {
        "created": [],
        "skipped": [],
        "errors": []
    }

    for employee in hired:
        try:
            user = create_user(token, employee, "domain.com")
        except Exception:
            logging.exception(f"Error processing hired employee {employee['Nr teczki']}")
            results["errors"].append(employee["Nr teczki"])
        else:
            if not user:
                results["skipped"].append(employee["Nr teczki"])
                continue

            user_id = user["id"]

            try:
                add_user_to_group(token, user_id, GROUP_PRODUKCJA_ALL)
                add_user_to_group(token, user_id, GROUP_COMPANY)
            except Exception:
                logging.exception(f"Group assignment failed for {employee['Nr teczki']}")

            results["created"].append(employee["Nr teczki"])

    return results


def normalize_name(text):
    polish_map = str.maketrans({
        "Ą": "A", "ą": "a",
        "Ć": "C", "ć": "c",
        "Ę": "E", "ę": "e",
        "Ł": "L", "ł": "l",
        "Ń": "N", "ń": "n",
        "Ó": "O", "ó": "o",
        "Ś": "S", "ś": "s",
        "Ż": "Z", "ż": "z",
        "Ź": "Z", "ź": "z"
    })
    return text.translate(polish_map)


def generate_unique_upn(token, first_name, last_name, domain):
    first = normalize_name(first_name)
    last = normalize_name(last_name)

    base = f"{first}.{last}".lower()
    base = re.sub(r"[^a-z0-9.]", "", base)

    counter = 0

    while True:
        suffix = str(counter) if counter > 0 else ""
        upn = f"{base}{suffix}@{domain}"

        if not email_exists(token, upn):
            return upn

        counter += 1


def generate_password(length=16):
    return (
        secrets.choice(string.ascii_lowercase) +
        secrets.choice(string.ascii_uppercase) +
        secrets.choice(string.digits) +
        secrets.choice("!@#$%^&*") +
        ''.join(secrets.choice(string.ascii_letters + string.digits) for _ in range(length - 4))
    )


def create_user(token, employee, domain):
    existing_user = find_user_by_employee_id(token, employee["Nr teczki"])
    if existing_user:
        logging.info(f"User already exists for employee ID {employee['Nr teczki']}")
        return None
    
    upn = generate_unique_upn(token, employee["Imię"], employee["Nazwisko"].split("-")[-1], domain)
    password = generate_password()

    url = "https://graph.microsoft.com/v1.0/users"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }

    body = {
        "accountEnabled": True,
        "displayName": f"{employee['Imię']} {employee['Nazwisko']}",
        "mailNickname": upn.split("@")[0],
        "userPrincipalName": upn,
        "mail": upn,
        "givenName": employee["Imię"],
        "surname": employee["Nazwisko"],
        "jobTitle": employee["Stanowisko"],
        "employeeId": employee["Nr teczki"],
        "userType": "Member",
        "passwordProfile": {
            "forceChangePasswordNextSignIn": True,
            "password": password
        }
    }

    logging.info(body)

    response = request_with_retry("POST", url, headers=headers, json=body)
    
    if response.status_code == 201:
        user = response.json()
        logging.info(f"User created: {upn}")
        return user
    else:
        logging.error(f"Failed to create user: {response.text}")
        return None
    

def add_user_to_group(token, user_id, group_id):
    url = f"https://graph.microsoft.com/v1.0/groups/{group_id}/members/$ref"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }

    body = {
        "@odata.id": f"https://graph.microsoft.com/v1.0/directoryObjects/{user_id}"
    }

    response = request_with_retry("POST", url, headers=headers, json=body)

    if response.status_code == 204:
        logging.info(f"User added to group {group_id}")
    else:
        logging.warning(f"Failed to add user to group {group_id}: {response.text}")


def process_fired(token, fired):
    results = {
        "blocked": [],
        "skipped": [],
        "errors": []
    }

    for employee in fired:
        try:
            success = block_employee_by_id_if_not_blocked(token, employee["Nr teczki"])
        except Exception:
            logging.exception(f"Error processing fired employee {employee['Nr teczki']}")
            results["errors"].append(employee["Nr teczki"])
        else:
            if success:
                results["blocked"].append(employee["Nr teczki"])
            else:
                results["skipped"].append(employee["Nr teczki"])
    
    return results


def block_employee_by_id_if_not_blocked(token, employee_id):
    user = find_user_by_employee_id(token, employee_id)
    
    if not user:
        logging.info(f"No user found with employee ID {employee_id}")
        return False

    user_id = user["id"]
    
    url = f"https://graph.microsoft.com/v1.0/users/{user_id}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    body = {
        "accountEnabled": False
    }
    
    response = request_with_retry("PATCH", url, headers=headers, json=body)
    
    if response.status_code == 204:
        logging.info(f"User {user.get('displayName')} blocked successfully")
        return True
    else:
        logging.error(f"Failed to block user {user.get('displayName')}: {response.text}")
        return False


def find_user_by_employee_id(token, employee_id):
    url = "https://graph.microsoft.com/v1.0/users"

    headers = {
        "Authorization": f"Bearer {token}"
    }

    params = {
        "$filter": f"employeeId eq '{employee_id}'"
    }

    response = request_with_retry("GET", url, headers=headers, params=params)
    data = response.json()

    return data["value"][0] if data["value"] else None


def user_exists_by_upn(token, upn):
    url = f"https://graph.microsoft.com/v1.0/users/{upn}"

    headers = {
        "Authorization": f"Bearer {token}"
    }

    try:
        request_with_retry("GET", url, headers=headers)
        return True
    except Exception as e:
        if "404" in str(e):
            return False
        raise

def email_exists(token: str, email: str) -> bool:
    url = "https://graph.microsoft.com/v1.0/users"
    headers = {
        "Authorization": f"Bearer {token}"
    }
    params = {
        "$filter": f"mail eq '{email}' or userPrincipalName eq '{email}'",
        "$select": "id,mail,userPrincipalName"
    }

    response = request_with_retry("GET", url, headers=headers, params=params)
    data = response.json()
    return len(data.get("value", [])) > 0


def reassign_disabled_users_from_group(token, source_group_id, target_group_id):
    headers = {"Authorization": f"Bearer {token}"}
    url = f"https://graph.microsoft.com/v1.0/groups/{source_group_id}/members?$select=id,displayName,accountEnabled"

    results = {"moved": [], "errors": []}

    while url:
        response = request_with_retry("GET", url, headers=headers)
        data = response.json()
        members = data.get("value", [])

        disabled_members = [u for u in members if u.get("accountEnabled") is False]

        for user in disabled_members:
            user_id = user["id"]
            display_name = user.get("displayName", "<no name>")

            try:
                del_url = f"https://graph.microsoft.com/v1.0/groups/{source_group_id}/members/{user_id}/$ref"
                del_resp = request_with_retry("DELETE", del_url, headers=headers)
                if del_resp.status_code != 204:
                    raise RuntimeError(f"Failed to remove {display_name}: {del_resp.text}")

                add_url = f"https://graph.microsoft.com/v1.0/groups/{target_group_id}/members/$ref"
                add_body = {"@odata.id": f"https://graph.microsoft.com/v1.0/users/{user_id}"}
                add_resp = request_with_retry("POST", add_url, headers=headers, json=add_body)
                if add_resp.status_code not in (204, 201):
                    raise RuntimeError(f"Failed to add {display_name}: {add_resp.text}")

                results["moved"].append(display_name)
                logging.info(f"Moved disabled user {display_name} from group X to Y")

            except Exception as e:
                logging.error(f"Error processing {display_name}: {e}")
                results["errors"].append({"user": display_name, "error": str(e)})

        url = data.get("@odata.nextLink")

    return results

