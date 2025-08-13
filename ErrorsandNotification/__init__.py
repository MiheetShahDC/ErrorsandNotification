import logging
import azure.functions as func
import requests
import json
import msal
import sys
import re
from collections import defaultdict
from .semantic_model_errors import get_error_category 

# --- Helper Functions (Re-used from previous ROPC script) ---

def get_access_token_ropc(tenant_id, client_id, username, password):
    """Acquires an access token using the Resource Owner Password Credentials (ROPC) flow."""
    if not all([tenant_id, client_id, username, password]):
        print("Error: All credentials must be provided.")
        return None
    AUTHORITY = f"https://login.microsoftonline.com/{tenant_id}"
    SCOPES = ["https://analysis.windows.net/powerbi/api/.default"]
    app = msal.PublicClientApplication(client_id=client_id, authority=AUTHORITY)
    try:
        print("Acquiring access token via username/password (ROPC) flow...")
        result = app.acquire_token_by_username_password(username=username, password=password, scopes=SCOPES)
        if "access_token" in result:
            print("Access token acquired successfully.")
            return result["access_token"]
        else:
            print(f"Error acquiring token: {result.get('error_description', result.get('error', 'Unknown error'))}")
            return None
    except Exception as e:
        print(f"An unexpected error occurred during token acquisition: {e}")
        return None

def make_api_request(method, url, access_token):
    """Generic function to make API requests with Authorization header."""
    headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}
    try:
        print(f"Requesting: {method} {url}")
        response = requests.request(method.upper(), url, headers=headers)
        response.raise_for_status()
        return response.json()
    except requests.exceptions.HTTPError as e:
        print(f"HTTP Error: {e.response.status_code} - {e.response.text}")
        return None
    except requests.exceptions.RequestException as e:
        print(f"Network or request error: {e}")
        return None
    except json.JSONDecodeError:
        print(f"Error decoding JSON response: {response.text}")
        return None

def parse_pbi_error_json(json_string, is_main_error=False):
    """Parses the serviceExceptionJson string from Power BI API response."""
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

# --- MODIFIED: Function with dynamic, common-prefix-based sub-grouping ---
def group_and_deduplicate_messages(messages, attempt_error_code=""):
    """
    Dynamically groups and deduplicates similar error messages,
    creating sub-groups based on common error prefixes and applying
    custom formatting for specific error types.
    """
    if not messages:
        return "No detailed messages."
    
    unique_messages = list(set(messages))
    category_grouped = defaultdict(list)
    
    # Step 1: Group messages by their semantic category
    for msg in unique_messages:
        msg_code_match = re.match(r'(0x[0-9A-Fa-f]+):\s*(.*)', msg)
        clean_msg_content = msg_code_match.group(2) if msg_code_match else msg
        category = get_error_category(clean_msg_content)
        category_grouped[category].append(msg)

    # Step 2: Format the output based on categories, applying custom logic where needed
    formatted_output_lines = []
    group_counter = 1
    
    sorted_categories = sorted(category_grouped.keys())

    for category in sorted_categories:
        msgs = category_grouped[category]
        if not msgs:
            continue

        formatted_output_lines.append("")
        
        # --- CUSTOM: AuthenticationError Formatting ---
        if category == "AuthenticationError":
            formatted_output_lines.append(f"- Group {group_counter}: {category}")
            for msg in msgs:
                # Rule for AADSTS700082
                match_700082 = re.search(r"AADSTS700082: (.*?)The token was issued on (.*?)Z and was inactive for (.*?)Trace ID: (.*?)Correlation ID: (.*?)Timestamp: (.*?)Z", msg)
                
                # New rule for AADSTS50173
                match_50173 = re.search(r"AADSTS50173: (.*?)The grant was issued on '(.*?)' and the TokensValidFrom date.*?is '(.*?)'", msg)

                if match_700082:
                    error_message, issued_date, inactive_duration, trace_id, correlation_id, timestamp = match_700082.groups()
                    days = inactive_duration.split('.')[0]
                    formatted_output_lines.append(f"  - Error: {error_message.strip()}")
                    formatted_output_lines.append(f"  - Token issued: {issued_date}Z")
                    formatted_output_lines.append(f"  - Inactive duration: {days} days")
                elif match_50173:
                    error_message, grant_date, valid_from_date = match_50173.groups()
                    formatted_output_lines.append(f"  - Error: {error_message.strip()}")
                    formatted_output_lines.append(f"  - Grant issued: {grant_date}")
                    formatted_output_lines.append(f"  - Tokens valid from: {valid_from_date}")
                else:
                    # Fallback for other AuthenticationErrors
                    formatted_output_lines.append(f"  - {msg}")

        # --- CUSTOM: SchemaError Formatting (Dynamic) ---
        elif category == "SchemaError":
            formatted_output_lines.append(f"- Group {group_counter}: {category}")
            table_to_columns = defaultdict(lambda: defaultdict(list))
            
            # The regex now captures three groups: column, source table, and calculation table
            for msg in msgs:
                match = re.search(r"Column '(.*?)' in table '(.*?)' cannot be found.*?Table: (.*?)\.", msg)
                if match:
                    column_name, source_table, calculation_table = match.groups()
                    if calculation_table not in table_to_columns[source_table][column_name]:
                        table_to_columns[source_table][column_name].append(calculation_table)

            if table_to_columns:
                formatted_output_lines.append("  - Error: Missing columns in the data source or model.")
                formatted_output_lines.append("  - Details:")
                for source_table, columns in sorted(table_to_columns.items()):
                    formatted_output_lines.append(f"    - Source Table: '{source_table}'")
                    for column_name, calc_tables in sorted(columns.items()):
                        formatted_output_lines.append(f"      - Missing Column: '{column_name}'")
                        formatted_output_lines.append(f"        - Referenced in: {', '.join([f"'{t}'" for t in sorted(calc_tables)])}")
            else:
                formatted_output_lines.append(f"  - {msgs[0]}") # Fallback if regex fails

        # --- General Formatting (for all other categories) ---
        else:
            formatted_output_lines.append(f"- Group {group_counter}: {category}")
            
            msgs.sort()
            if len(msgs) > 1:
                m1 = msgs[0]
                m2 = msgs[-1]
                i = 0
                while i < len(m1) and i < len(m2) and m1[i] == m2[i]:
                    i += 1
                common_prefix = m1[:i]
            else:
                common_prefix = msgs[0]

            sub_group_key = common_prefix.strip()
            if not sub_group_key:
                sub_group_key = "Other"

            temp_sub_groups = defaultdict(list)
            for msg in msgs:
                if msg.startswith(common_prefix):
                    cleaned_msg = msg[len(common_prefix):].strip()
                else:
                    cleaned_msg = msg
                
                if cleaned_msg:
                    temp_sub_groups[sub_group_key].append(cleaned_msg)
                else:
                    if not temp_sub_groups[sub_group_key]:
                        temp_sub_groups[sub_group_key] = []

            for sub_group_key, group_msgs in sorted(temp_sub_groups.items()):
                formatted_output_lines.append(f"  - {sub_group_key}: ")
                for msg in sorted(group_msgs):
                    formatted_output_lines.append(f"    - {msg}")

        group_counter += 1

    return "\n".join(formatted_output_lines)

def load_credentials_from_file(file_path="credentials.txt"):
    """Loads credentials and settings from a text file."""
    creds = {}
    required_keys = ["TENANT_ID", "CLIENT_ID", "USERNAME", "PASSWORD", "DATASET_ID", "ULTRAMSG_INSTANCE_ID", "ULTRAMSG_TOKEN", "ULTRAMSG_TO_NUMBER"]
    try:
        with open(file_path, 'r') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#'): continue
                key, value = line.split('=', 1)
                creds[key.strip()] = value.strip()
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
            creds['TOP_RECORDS'] = 50
        try:
            creds['FAILED_REFRESH_INDEX'] = int(creds.get('FAILED_REFRESH_INDEX', 2))
        except (ValueError, TypeError):
            creds['FAILED_REFRESH_INDEX'] = 2
        return creds
    except FileNotFoundError:
        print(f"Error: Credentials file '{file_path}' not found.")
        return None
    except ValueError as e:
        print(f"Error parsing line in '{file_path}': {e}")
        return None

def send_whatsapp_message(message_body, instance_id, token, to_number):
    """Sends a message to a specified WhatsApp number using the Ultramsg API."""
    if not all([instance_id, token, to_number, message_body]):
        print("Error: Missing Ultramsg credentials or message content. Cannot send message.")
        return
    url = f"https://api.ultramsg.com/{instance_id}/messages/chat"
    payload = {"token": token, "to": to_number, "body": message_body}
    headers = {'content-type': 'application/x-www-form-urlencoded'}
    try:
        print(f"\nAttempting to send a WhatsApp message to {to_number}...")
        response = requests.post(url, data=payload, headers=headers)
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

def get_failed_refresh_history(access_token, dataset_id, top_records, failed_attempt_index, group_id=None):
    """Fetches and formats details for a specific failed refresh attempt."""
    output_lines = []
    if not dataset_id:
        return False, "Error: Dataset ID cannot be empty."
    if group_id:
        url = f"{POWER_BI_API_URL}/groups/{group_id}/datasets/{dataset_id}/refreshes?$top={top_records}"
    else:
        url = f"{POWER_BI_API_URL}/datasets/{dataset_id}/refreshes?$top={top_records}"
    print(f"\nAttempting to retrieve the most recent {top_records} refresh entr(y)ies...")
    data = make_api_request('GET', url, access_token)
    if not data or 'value' not in data or not data['value']:
        return False, "No refresh history data found in the response."
    failed_count = 0
    target_refresh = None
    for refresh in data['value']:
        if refresh.get('status') == 'Failed':
            failed_count += 1
            if failed_count == failed_attempt_index:
                target_refresh = refresh
                break
    if target_refresh:
        start_time = target_refresh.get('startTime', 'N/A')
        output_lines.append(f"Failed Refresh (Index {failed_attempt_index}) at {start_time}")
        output_lines.append(f"API Refresh ID: {target_refresh.get('id', 'N/A')}")
        output_lines.append(f"Refresh Type: {target_refresh.get('refreshType', 'N/A')}")
        output_lines.append(f"Status: {target_refresh.get('status', 'N/A')}\n")
        
        output_lines.append("--- Error Details ---")
        primary_error_content = target_refresh.get('serviceExceptionJson', 'No main error message found.')
        # Find the pbi.error message, if present, to use as a simple description.
        try:
            error_json = json.loads(primary_error_content)
            pbi_error = error_json.get('error', {}).get('pbi.error', {})
            main_message = pbi_error.get('message', pbi_error.get('code', ''))
            if not main_message:
                # Fallback to the code if no message is present
                main_message = error_json.get('errorCode', 'N/A')
            primary_error_content = f"Code: {main_message}"
        except (json.JSONDecodeError, AttributeError):
            primary_error_content = "Code: " + target_refresh.get('errorCode', 'N/A')
        output_lines.append(f"{primary_error_content}\n")
        
        if 'refreshAttempts' in target_refresh and isinstance(target_refresh['refreshAttempts'], list) and target_refresh['refreshAttempts']:
            latest_attempt = target_refresh['refreshAttempts'][0]
            attempt_error_content = parse_pbi_error_json(latest_attempt.get('serviceExceptionJson'), is_main_error=False)
            output_lines.append(f"--- Refresh Attempt Details ---")
            output_lines.append(f"Attempt Status: {latest_attempt.get('status', 'N/A')}")
            output_lines.append(attempt_error_content)
        
        return True, "\n".join(output_lines)
    else:
        return False, f"No failed refresh found at index {failed_attempt_index} within the last {top_records} records."

POWER_BI_API_URL = "https://api.powerbi.com/v1.0/myorg"

def main(event: func.EventGridEvent) -> None:
    """
    This function is triggered by an Azure Event Grid event, specifically
    a Power BI dataset refresh completion event. It checks for refresh
    failures and sends a WhatsApp message with the error details.
    """
    logging.info('Python Event Grid trigger function processed an event.')
    
    try:
        event_data = event.get_json()
        logging.info(f"Received Event: {event_data}")
        
        # Check if the event is a Power BI dataset refresh failure
        if event_data.get("datasetRefreshStatus") != "Failure":
            logging.info("Dataset refresh was successful. No action needed.")
            return

        # Load credentials from the credentials.txt file
        credentials = load_credentials_from_file("credentials.txt")
        if not credentials:
            logging.error("Error: Credentials could not be loaded.")
            return

        # Assign credentials to local variables
        TENANT_ID = credentials.get("TENANT_ID")
        CLIENT_ID = credentials.get("CLIENT_ID")
        USERNAME = credentials.get("USERNAME")
        PASSWORD = credentials.get("PASSWORD")
        IS_MY_WORKSPACE = credentials.get("IS_MY_WORKSPACE")
        GROUP_ID = credentials.get("GROUP_ID")
        DATASET_ID = credentials.get("DATASET_ID")
        TOP_RECORDS = credentials.get("TOP_RECORDS")
        FAILED_REFRESH_INDEX = credentials.get("FAILED_REFRESH_INDEX")
        ULTRAMSG_INSTANCE_ID = credentials.get("ULTRAMSG_INSTANCE_ID")
        ULTRAMSG_TOKEN = credentials.get("ULTRAMSG_TOKEN")
        ULTRAMSG_TO_NUMBER = credentials.get("ULTRAMSG_TO_NUMBER")

        # Get the Power BI access token
        access_token = get_access_token_ropc(TENANT_ID, CLIENT_ID, USERNAME, PASSWORD)
        if not access_token:
            logging.error("Error: Failed to acquire Power BI access token.")
            return

        # Get the failed refresh history
        if IS_MY_WORKSPACE:
            failure_found, message_content = get_failed_refresh_history(
                access_token, DATASET_ID, TOP_RECORDS, FAILED_REFRESH_INDEX
            )
        else:
            failure_found, message_content = get_failed_refresh_history(
                access_token, DATASET_ID, TOP_RECORDS, FAILED_REFRESH_INDEX, GROUP_ID
            )

        if failure_found:
            # Send the WhatsApp message
            send_whatsapp_message(
                message_content, ULTRAMSG_INSTANCE_ID, ULTRAMSG_TOKEN, ULTRAMSG_TO_NUMBER
            )
            logging.info("WhatsApp message sent successfully.")
        else:
            logging.info(f"No failed refresh found to report. Details: {message_content}")
            
    except Exception as e:
        logging.error(f"An unexpected error occurred: {e}")