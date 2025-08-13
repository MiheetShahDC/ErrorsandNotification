import requests
import json
import msal
import sys
import re
import os
import logging
import azure.functions as func
from collections import defaultdict

# --- Configuration (These will be populated from Application Settings) ---
POWER_BI_API_URL = "https://api.powerbi.com/v1.0/myorg"

# Create a new function app
app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

# --- Helper Functions (Re-used and adapted) ---

def get_access_token_ropc(tenant_id, client_id, username, password):
    """
    Acquires an access token using the Resource Owner Password Credentials (ROPC) flow.
    """
    if not all([tenant_id, client_id, username, password]):
        logging.error("Error: All credentials (Tenant ID, Client ID, Username, Password) must be provided.")
        return None

    AUTHORITY = f"https://login.microsoftonline.com/{tenant_id}"
    SCOPES = ["https://analysis.windows.net/powerbi/api/.default"]

    app_instance = msal.PublicClientApplication(
        client_id=client_id,
        authority=AUTHORITY
    )

    try:
        logging.info("Acquiring access token via username/password (ROPC) flow...")
        result = app_instance.acquire_token_by_username_password(
            username=username,
            password=password,
            scopes=SCOPES
        )

        if "access_token" in result:
            logging.info("Access token acquired successfully.")
            return result["access_token"]
        else:
            logging.error(f"Error acquiring token: {result.get('error_description', result.get('error', 'Unknown error'))}")
            if "correlation_id" in result:
                logging.error(f"Correlation ID: {result['correlation_id']}")
            return None
    except Exception as e:
        logging.error(f"An unexpected error occurred during token acquisition: {e}")
        return None

def make_api_request(method, url, access_token):
    """
    Generic function to make API requests with Authorization header.
    """
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }

    try:
        logging.info(f"Requesting: {method} {url}")
        response = requests.request(method.upper(), url, headers=headers)
        response.raise_for_status()
        return response.json()

    except requests.exceptions.HTTPError as e:
        logging.error(f"HTTP Error: {e.response.status_code} - {e.response.text}")
        if e.response.status_code == 403:
            logging.error("Forbidden: The user account might not have permissions to access this Power BI resource.")
        elif e.response.status_code == 401:
            logging.error("Unauthorized: Access token might be invalid or expired.")
        elif e.response.status_code == 404:
            logging.error("Not Found: Double-check your Group ID (if applicable) and Dataset ID for correctness.")
        return None
    except requests.exceptions.RequestException as e:
        logging.error(f"Network or request error: {e}")
        return None
    except json.JSONDecodeError:
        logging.error(f"Error decoding JSON response: {response.text}")
        return None

# --- Function to robustly parse Power BI error JSONs ---
def parse_pbi_error_json(json_string, is_main_error=False):
    """
    Parses the serviceExceptionJson string from Power BI API response.
    """
    if not json_string:
        return "No error details available."

    try:
        outer_error = json.loads(json_string)
        error_code = outer_error.get('errorCode', 'N/A')
        error_description = outer_error.get('errorDescription', '')

        if isinstance(error_description, str) and error_description.strip().startswith('{') and error_description.strip().endswith('}'):
            try:
                inner_error = json.loads(error_description)
                pbi_error = inner_error.get('error', {}).get('pbi.error', {})

                if is_main_error:
                    details = pbi_error.get('details')
                    if details and isinstance(details, list):
                        for detail in details:
                            if detail.get('code') == 'DM_ErrorDetailNameCode_UnderlyingErrorMessage':
                                underlying_message = detail.get('detail', {}).get('value')
                                if underlying_message:
                                    clean_message = re.sub(r'<oii>(.*?)</oii>', r'\1', underlying_message).strip()
                                    return f"Code: {error_code}\nDetailed Message: {clean_message}"
                    main_message = pbi_error.get('message', inner_error.get('error', {}).get('message', ''))
                    if main_message:
                        clean_message = re.sub(r'<oii>(.*?)</oii>', r'\1', main_message).strip()
                        return f"Code: {error_code}\nMessage: {clean_message}"
                    return f"Code: {error_code}\nRaw Inner Details: {json.dumps(inner_error, indent=2)}"

                if not is_main_error:
                    messages = []
                    details = pbi_error.get('details')
                    if details and isinstance(details, list):
                        for detail in details:
                            if detail.get('code') == 'DM_ErrorDetailNameCode_UnderlyingErrorMessage':
                                underlying_message = detail.get('detail', {}).get('value')
                                if underlying_message:
                                    messages.append(re.sub(r'<oii>(.*?)</oii>', r'\1', underlying_message).strip())
                    
                    if pbi_error.get('message'):
                        messages.append(re.sub(r'<oii>(.*?)</oii>', r'\1', pbi_error.get('message')).strip())

                    if error_description and not error_description.strip().startswith('{'):
                        lines = [re.sub(r'<oii>(.*?)</oii>', r'\1', line).strip() for line in error_description.splitlines() if line.strip()]
                        messages.extend(lines)

                    processed_messages = group_and_deduplicate_messages(messages, attempt_error_code=error_code)
                    return f"Code: {error_code}\n" + processed_messages if processed_messages else f"Code: {error_code}\nNo specific error message found in attempts."

            except json.JSONDecodeError:
                pass

        if not is_main_error:
            messages = []
            if error_description:
                lines = [re.sub(r'<oii>(.*?)</oii>', r'\1', line).strip() for line in error_description.splitlines() if line.strip()]
                messages.extend(lines)
            
            processed_messages = group_and_deduplicate_messages(messages, attempt_error_code=error_code)
            return f"Code: {error_code}\n" + processed_messages if processed_messages else f"Code: {error_code}\nNo specific error message found."
        else:
            clean_description = re.sub(r'<oii>(.*?)</oii>', r'\1', error_description).strip()
            return f"Code: {error_code}\nDescription: {clean_description}"

    except json.JSONDecodeError:
        if not is_main_error:
            messages = []
            lines = [re.sub(r'<oii>(.*?)</oii>', r'\1', line).strip() for line in json_string.splitlines() if line.strip()]
            messages.extend(lines)
            processed_messages = group_and_deduplicate_messages(messages, attempt_error_code="N/A_CODE")
            return f"Raw Error Content: {json_string.splitlines()[0].strip()}...\n" + processed_messages if processed_messages else f"Raw Error Content: {json_string}"
        else:
            clean_json_string = re.sub(r'<oii>(.*?)</oii>', r'\1', json_string).strip()
            return f"Raw Error Content: {clean_json_string}"
    except Exception as e:
        clean_json_string = re.sub(r'<oii>(.*?)</oii>', r'\1', json_string).strip()
        return f"Error parsing exception JSON: {e}\nRaw Content: {clean_json_string}"

def group_and_deduplicate_messages(messages, attempt_error_code=""):
    """
    Dynamically groups and deduplicates similar error messages using fuzzy matching.
    """
    if not messages:
        return "No detailed messages."

    unique_messages = set(messages)
    
    def normalize_message(msg):
        msg = re.sub(r'0x[0-9A-Fa-f]+', 'CODE', msg)
        msg = re.sub(r'\d{4}-\d{2}-\d{2}.*?(?=\s|$)', 'DATETIME', msg)
        msg = re.sub(r'([A-Za-z0-9_-]{10,})', 'VAR', msg)
        msg = re.sub(r"'.+?'", "'VAR'", msg)
        return msg.strip()

    normalized_map = {msg: normalize_message(msg) for msg in unique_messages}
    grouped = defaultdict(set)

    for msg in unique_messages:
        msg_code_match = re.match(r'(0x[0-9A-Fa-f]+):\s*(.*)', msg)
        msg_code = msg_code_match.group(1) if msg_code_match else attempt_error_code
        clean_msg_content = msg_code_match.group(2) if msg_code_match else msg

        category = get_error_category(clean_msg_content)
        formatted_msg = f"{msg_code}: {clean_msg_content}" if msg_code != "N/A_CODE" else clean_msg_content
        grouped[category].add(formatted_msg)

    formatted_output_lines = []

    for i, (category, group_msgs) in enumerate(sorted(grouped.items()), start=1):
        formatted_output_lines.append(f"         - Group {i}: {category}")
        for msg in sorted(group_msgs):
            msg_code_match = re.match(r'(0x[0-9A-Fa-f]+):\s*(.*)', msg)
            msg_code = msg_code_match.group(1) if msg_code_match else attempt_error_code
            msg_text = msg_code_match.group(2) if msg_code_match else msg
            final_msg = f"{msg_code}: {msg_text}" if msg_code != "N/A_CODE" else msg_text
            formatted_output_lines.append(f"           - {final_msg}")

    return "\n".join(formatted_output_lines)

def get_failed_refresh_history(access_token, dataset_id, group_id=None):
    """
    Fetches the most recent refresh entry for a specific Power BI dataset.
    """
    if not dataset_id:
        logging.error("Error: Dataset ID cannot be empty.")
        return False

    top_records = 1
    
    if group_id:
        url = f"{POWER_BI_API_URL}/groups/{group_id}/datasets/{dataset_id}/refreshes?$top={top_records}"
    else:
        url = f"{POWER_BI_API_URL}/datasets/{dataset_id}/refreshes?$top={top_records}"
        logging.info("Note: Querying a dataset in 'My Workspace'.")

    logging.info(f"Attempting to retrieve the most recent refresh entry...")
    data = make_api_request('GET', url, access_token)

    if data and 'value' in data and data['value']:
        latest_refresh = data['value'][0]
        
        if latest_refresh.get('status') == 'Failed':
            start_time = latest_refresh.get('startTime', 'N/A')
            logging.info("\n============================================================")
            logging.warning(f"FAILED: The most recent refresh starting at {start_time} has an error.")
            logging.info("============================================================")
            
            logging.info(f"   API Refresh ID: {latest_refresh.get('id', 'N/A')}")
            logging.info(f"   Refresh Type: {latest_refresh.get('refreshType', 'N/A')}")
            logging.info(f"   Start Time: {latest_refresh.get('startTime', 'N/A')}")
            logging.info(f"   End Time: {latest_refresh.get('endTime', 'N/A')}")
            logging.info(f"   Status: {latest_refresh.get('status', 'N/A')}")
            
            logging.warning("\n   >>> PRIMARY ERROR DETAILS:")
            primary_error_content = parse_pbi_error_json(latest_refresh.get('serviceExceptionJson'), is_main_error=True)
            for line in primary_error_content.splitlines():
                logging.warning(f"       {line}")
            
            if 'refreshAttempts' in latest_refresh and isinstance(latest_refresh['refreshAttempts'], list) and latest_refresh['refreshAttempts']:
                logging.warning("\n   >>> REFRESH ATTEMPTS DETAILS:")
                latest_attempt = latest_refresh['refreshAttempts'][0]
                
                logging.warning(f"\n     Attempt [{1}] (ID: {latest_attempt.get('attemptId', 'N/A')})")
                logging.warning(f"       Status: {latest_attempt.get('status', 'N/A')}")
                attempt_error_content = parse_pbi_error_json(latest_attempt.get('serviceExceptionJson'), is_main_error=False)
                logging.warning("       Error:")
                for line in attempt_error_content.splitlines():
                    logging.warning(f"         {line}")
            
            logging.info("\n============================================================")
            return True
        else:
            logging.info(f"\nThe most recent refresh for this dataset was successful. Status: {latest_refresh.get('status', 'N/A')}")
            logging.info("No errors to report.")
            return False
            
    elif data is not None:
        logging.warning("No refresh history data found in the response.")
    else:
        logging.error("An error occurred while retrieving refresh history.")
        
    return False

# --- Main Azure Functions entry point using the new decorator model ---
@app.route(route="RefreshChecker")
def RefreshChecker(req: func.HttpRequest) -> func.HttpResponse:
    logging.info('Python HTTP trigger function processed a request.')

    # Get credentials from environment variables (Application Settings)
    TENANT_ID = os.environ.get('TENANT_ID')
    CLIENT_ID = os.environ.get('CLIENT_ID')
    USERNAME = os.environ.get('USERNAME')
    PASSWORD = os.environ.get('PASSWORD')
    IS_MY_WORKSPACE_STR = os.environ.get('IS_MY_WORKSPACE', 'False')
    GROUP_ID = os.environ.get('GROUP_ID')
    DATASET_ID = os.environ.get('DATASET_ID')

    if not all([TENANT_ID, CLIENT_ID, USERNAME, PASSWORD, DATASET_ID]):
        logging.error("One or more required Application Settings are missing.")
        return func.HttpResponse(
             "Internal Server Error: Missing required credentials or dataset ID.",
             status_code=500
        )
    
    IS_MY_WORKSPACE = IS_MY_WORKSPACE_STR.lower() == 'true'

    if not IS_MY_WORKSPACE and not GROUP_ID:
        logging.error("GROUP_ID is required when IS_MY_WORKSPACE is False.")
        return func.HttpResponse(
             "Internal Server Error: GROUP_ID is not set for a group workspace.",
             status_code=500
        )

    access_token = get_access_token_ropc(TENANT_ID, CLIENT_ID, USERNAME, PASSWORD)

    if not access_token:
        logging.error("Failed to obtain access token.")
        return func.HttpResponse(
             "Authentication failed. Please check your credentials.",
             status_code=401
        )

    if IS_MY_WORKSPACE:
        failure_found = get_failed_refresh_history(access_token, DATASET_ID)
    else:
        failure_found = get_failed_refresh_history(access_token, DATASET_ID, GROUP_ID)

    if failure_found:
        return func.HttpResponse("Found failed refresh. Check logs for details.", status_code=200)
    else:
        return func.HttpResponse("No failed refreshes found in the latest entry.", status_code=200)                                                                                                                                                                                                                                                                                                                                                                                                   