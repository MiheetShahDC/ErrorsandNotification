import requests
import json
import msal
import sys
import re
from collections import defaultdict
from semantic_model_errors import SemanticModelError, get_error_category

# --- Configuration ---
TENANT_ID = None
CLIENT_ID = None
USERNAME = None
PASSWORD = None
GROUP_ID = None
DATASET_ID = None
IS_MY_WORKSPACE = False
TOP_RECORDS = 50

# --- NEW: Ultramsg Configuration ---
ULTRAMSG_INSTANCE_ID = None
ULTRAMSG_TOKEN = None
ULTRAMSG_TO_NUMBER = None

POWER_BI_API_URL = "https://api.powerbi.com/v1.0/myorg"

# --- Helper Functions (Re-used from previous ROPC script) ---

def get_access_token_ropc(tenant_id, client_id, username, password):
    """
    Acquires an access token using the Resource Owner Password Credentials (ROPC) flow.
    Requires tenant_id, client_id, username, and password as arguments.
    """
    if not all([tenant_id, client_id, username, password]):
        print("Error: All credentials (Tenant ID, Client ID, Username, Password) must be provided.")
        return None

    AUTHORITY = f"https://login.microsoftonline.com/{tenant_id}"
    SCOPES = ["https://analysis.windows.net/powerbi/api/.default"]

    app = msal.PublicClientApplication(
        client_id=client_id,
        authority=AUTHORITY
    )

    try:
        print("Acquiring access token via username/password (ROPC) flow...")
        result = app.acquire_token_by_username_password(
            username=username,
            password=password,
            scopes=SCOPES
        )

        if "access_token" in result:
            print("Access token acquired successfully.")
            return result["access_token"]
        else:
            print(f"Error acquiring token: {result.get('error_description', result.get('error', 'Unknown error'))}")
            if "correlation_id" in result:
                print(f"Correlation ID: {result['correlation_id']}")
            print("\nPossible reasons for ROPC failure:")
            print("- MFA is enabled for the user account.")
            print("- ROPC flow is disabled in your Azure AD tenant policy.")
            print("- Incorrect username or password.")
            print("- Client ID is not configured for public client/ROPC flow.")
            return None
    except Exception as e:
        print(f"An unexpected error occurred during token acquisition: {e}")
        return None

def make_api_request(method, url, access_token):
    """
    Generic function to make API requests with Authorization header.
    Handles common error responses.
    """
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }

    try:
        print(f"Requesting: {method} {url}")
        response = requests.request(method.upper(), url, headers=headers)
        response.raise_for_status()
        return response.json()

    except requests.exceptions.HTTPError as e:
        print(f"HTTP Error: {e.response.status_code} - {e.response.text}")
        if e.response.status_code == 403:
            print("Forbidden: The user account might not have permissions to access this Power BI resource.")
        elif e.response.status_code == 401:
            print("Unauthorized: Access token might be invalid or expired.")
        elif e.response.status_code == 404:
            print("Not Found: Double-check your Group ID (if applicable) and Dataset ID for correctness. The user might not have access to see this resource.")
        return None
    except requests.exceptions.RequestException as e:
        print(f"Network or request error: {e}")
        return None
    except json.JSONDecodeError:
        print(f"Error decoding JSON response: {response.text}")
        return None

# --- MODIFIED: Function to robustly parse Power BI error JSONs, returns a string ---
def parse_pbi_error_json(json_string, is_main_error=False):
    """
    Parses the serviceExceptionJson string from Power BI API response.
    It attempts to extract the most relevant error message, handling nested JSON.
    For attempt-level errors, it groups similar messages.
    Returns the formatted error message as a string.
    """
    if not json_string:
        return "No error details available."

    try:
        outer_error = json.loads(json_string)
        error_code = outer_error.get('errorCode', 'N/A')
        error_description = outer_error.get('errorDescription', '')

        # Attempt to parse inner errorDescription if it looks like a JSON string
        if isinstance(error_description, str) and error_description.strip().startswith('{') and error_description.strip().endswith('}'):
            try:
                inner_error = json.loads(error_description)
                pbi_error = inner_error.get('error', {}).get('pbi.error', {})

                # If it's the main error, we want the most specific underlying message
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

                # For refresh attempt errors, collect all messages for grouping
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
                pass # Fall through to handling as plain string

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
    Returns a formatted string of the grouped messages.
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
        formatted_output_lines.append(f"    - Group {i}: {category}")
        for msg in sorted(group_msgs):
            msg_code_match = re.match(r'(0x[0-9A-Fa-f]+):\s*(.*)', msg)
            msg_code = msg_code_match.group(1) if msg_code_match else attempt_error_code
            msg_text = msg_code_match.group(2) if msg_code_match else msg
            final_msg = f"{msg_code}: {msg_text}" if msg_code != "N/A_CODE" else msg_text
            formatted_output_lines.append(f"      - {final_msg}")
    
    return "\n".join(formatted_output_lines)


# --- NEW: Function to load credentials from file ---
def load_credentials_from_file(file_path="credentials.txt"):
    """Loads credentials and settings from a text file."""
    creds = {}
    required_keys = ["TENANT_ID", "CLIENT_ID", "USERNAME", "PASSWORD", "DATASET_ID", "ULTRAMSG_INSTANCE_ID", "ULTRAMSG_TOKEN", "ULTRAMSG_TO_NUMBER"]

    try:
        with open(file_path, 'r') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#'):
                    continue
                
                key, value = line.split('=', 1)
                creds[key.strip()] = value.strip()
        
        # Validate that all required keys are present
        for key in required_keys:
            if key not in creds or not creds[key]:
                print(f"Error: Missing or empty required key '{key}' in '{file_path}'.")
                return None
        
        if creds.get('IS_MY_WORKSPACE', 'False').lower() == 'false' and not creds.get('GROUP_ID'):
            print("Error: For a group workspace, 'GROUP_ID' must be provided.")
            return None

        creds['IS_MY_WORKSPACE'] = creds.get('IS_MY_WORKSPACE', 'False').lower() == 'true'
        
        try:
            creds['TOP_RECORDS'] = int(creds.get('TOP_RECORDS', 50))
        except (ValueError, TypeError):
            print("Warning: Invalid value for TOP_RECORDS. Using default of 50.")
            creds['TOP_RECORDS'] = 50

        return creds

    except FileNotFoundError:
        print(f"Error: Credentials file '{file_path}' not found.")
        print("Please create the file with your credentials as specified in the instructions.")
        return None
    except ValueError as e:
        print(f"Error parsing line in '{file_path}': {e}")
        print("Ensure each line is in 'KEY=VALUE' format with no spaces around '='.")
        return None

# --- NEW: Function to send WhatsApp message via Ultramsg API ---
def send_whatsapp_message(message_body, instance_id, token, to_number):
    """
    Sends a message to a specified WhatsApp number using the Ultramsg API.
    """
    if not all([instance_id, token, to_number, message_body]):
        print("Error: Missing Ultramsg credentials or message content. Cannot send message.")
        return

    url = f"https://api.ultramsg.com/{instance_id}/messages/chat"
    
    payload = {
        "token": token,
        "to": to_number,
        "body": message_body
    }
    
    headers = {
        'content-type': 'application/x-www-form-urlencoded'
    }

    try:
        print(f"\nAttempting to send a WhatsApp message to {to_number}...")
        response = requests.post(url, data=payload, headers=headers)
        
        # --- ADDED DEBUGGING LINE ---
        print(f"Ultramsg API Raw Response: {response.text}")
        
        response.raise_for_status()
        
        response_json = response.json()
        if response_json.get("sent"):
            print("WhatsApp message sent successfully!")
        else:
            print(f"Error sending WhatsApp message: {response_json.get('error')}")
            print(f"Full response: {response.text}")
            
    except requests.exceptions.RequestException as e:
        print(f"Network or request error sending WhatsApp message: {e}")
    except json.JSONDecodeError:
        print(f"Error decoding JSON response from Ultramsg API: {response.text}")

# --- MODIFIED: Function to return refresh history as a string ---
def get_failed_refresh_history(access_token, dataset_id, top_records, group_id=None):
    """
    Fetches the most recent refresh entries, captures the formatted output
    as a string, and returns it along with a boolean indicating if failures
    were found.
    """
    output_lines = []
    
    if not dataset_id:
        output_lines.append("Error: Dataset ID cannot be empty.")
        return False, "\n".join(output_lines)

    if group_id:
        url = f"{POWER_BI_API_URL}/groups/{group_id}/datasets/{dataset_id}/refreshes?$top={top_records}"
    else:
        url = f"{POWER_BI_API_URL}/datasets/{dataset_id}/refreshes?$top={top_records}"
        output_lines.append("Note: Querying a dataset in 'My Workspace'.")

    output_lines.append(f"\nAttempting to retrieve the most recent {top_records} refresh entr(y)ies...")
    data = make_api_request('GET', url, access_token)
    
    if not data or 'value' not in data or not data['value']:
        output_lines.append("No refresh history data found in the response.")
        return False, "\n".join(output_lines)

    failures_found = False
    
    for refresh in data['value']:
        if refresh.get('status') == 'Failed':
            failures_found = True
            
            start_time = refresh.get('startTime', 'N/A')
            output_lines.append("\n============================================================")
            output_lines.append(f"FAILED: A refresh starting at {start_time} has an error.")
            output_lines.append("============================================================")
            
            output_lines.append(f"   API Refresh ID: {refresh.get('id', 'N/A')}")
            output_lines.append(f"   Refresh Type: {refresh.get('refreshType', 'N/A')}")
            output_lines.append(f"   Start Time: {refresh.get('startTime', 'N/A')}")
            output_lines.append(f"   End Time: {refresh.get('endTime', 'N/A')}")
            output_lines.append(f"   Status: {refresh.get('status', 'N/A')}")
            
            output_lines.append("\n   >>> PRIMARY ERROR DETAILS:")
            primary_error_content = parse_pbi_error_json(refresh.get('serviceExceptionJson'), is_main_error=True)
            output_lines.append("       " + "\n       ".join(primary_error_content.splitlines()))
            
            if 'refreshAttempts' in refresh and isinstance(refresh['refreshAttempts'], list) and refresh['refreshAttempts']:
                output_lines.append("\n   >>> REFRESH ATTEMPTS DETAILS:")
                latest_attempt = refresh['refreshAttempts'][0]
                
                output_lines.append(f"\n     Attempt [{1}] (ID: {latest_attempt.get('attemptId', 'N/A')})")
                output_lines.append(f"       Status: {latest_attempt.get('status', 'N/A')}")
                attempt_error_content = parse_pbi_error_json(latest_attempt.get('serviceExceptionJson'), is_main_error=False)
                output_lines.append("       Error:")
                output_lines.append("         " + "\n         ".join(attempt_error_content.splitlines()))
            
            output_lines.append("\n============================================================")
            
    if not failures_found:
        output_lines.append("\nNo failed refreshes were found in the recent history.")
        
    return failures_found, "\n".join(output_lines)

# --- Main execution ---
if __name__ == "__main__":
    print("Welcome to the Power BI Failed Dataset Refresh History Viewer (using ROPC)! V2.0")
    print("-------------------------------------------------------------------------")
    print("WARNING: This method (username/password) is generally not recommended due to security risks,")
    print("MFA incompatibility, and potential future deprecation by Microsoft.")
    print("-------------------------------------------------------------------------")
    print("Attempting to load credentials from 'credentials.txt'...")

    credentials = load_credentials_from_file()

    if not credentials:
        sys.exit(1)

    TENANT_ID = credentials.get("TENANT_ID")
    CLIENT_ID = credentials.get("CLIENT_ID")
    USERNAME = credentials.get("USERNAME")
    PASSWORD = credentials.get("PASSWORD")
    IS_MY_WORKSPACE = credentials.get("IS_MY_WORKSPACE")
    GROUP_ID = credentials.get("GROUP_ID")
    DATASET_ID = credentials.get("DATASET_ID")
    TOP_RECORDS = credentials.get("TOP_RECORDS")

    # NEW: Load Ultramsg credentials
    ULTRAMSG_INSTANCE_ID = credentials.get("ULTRAMSG_INSTANCE_ID")
    ULTRAMSG_TOKEN = credentials.get("ULTRAMSG_TOKEN")
    ULTRAMSG_TO_NUMBER = credentials.get("ULTRAMSG_TO_NUMBER")

    access_token = get_access_token_ropc(TENANT_ID, CLIENT_ID, USERNAME, PASSWORD)

    if not access_token:
        print("Failed to obtain access token. Please check your credentials and Azure AD App setup. Exiting.")
        sys.exit(1)

    if IS_MY_WORKSPACE:
        failure_found, message_content = get_failed_refresh_history(access_token, DATASET_ID, TOP_RECORDS)
    else:
        failure_found, message_content = get_failed_refresh_history(access_token, DATASET_ID, TOP_RECORDS, GROUP_ID)

    # Print to console for local debugging
    print("\n--- Script Output ---\n")
    print(message_content)
    print("\n--- End of Script Output ---\n")
    
    # --- ADDED DEBUGGING LINES ---
    print(f"DEBUG: Failure found status is {failure_found}")
    print("DEBUG: Preparing to send WhatsApp message.")

    # Send the output to WhatsApp
    if failure_found:
        whatsapp_message = f"Power BI Refresh Alert:\n\n{message_content}"
        print("A failure was found. Sending the detailed report to WhatsApp...")
    else:
        whatsapp_message = f"Power BI Refresh Check:\n\n{message_content}"
        print("No failures were found. Sending a status update to WhatsApp...")

    # --- ADDED DEBUGGING LINE ---
    print("DEBUG: Calling send_whatsapp_message function.")
    send_whatsapp_message(whatsapp_message, ULTRAMSG_INSTANCE_ID, ULTRAMSG_TOKEN, ULTRAMSG_TO_NUMBER)