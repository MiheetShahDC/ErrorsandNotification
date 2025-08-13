import re
import difflib

# Fuzzy match threshold
FUZZY_MATCH_THRESHOLD = 0.8

# Define known categories and message patterns with optional weights
ERROR_PATTERNS = {
    "DataSourceError": [
        ("Data source credentials are missing", 1.0),
        ("The credentials provided for the OData source are invalid", 1.0),
        ("Cannot connect to the server", 1.0),
        ("The underlying connection was closed", 1.0),
        ("Login failed for user", 1.0),
        ("The remote name could not be resolved", 1.0),
        ("A network-related or instance-specific error occurred", 1.0),
        ("Named Pipes Provider, error 40", 1.0),
        ("The remote server returned an error: (401) Unauthorized", 1.0),
        ("Login timeout expired", 1.0),
        ("We couldn't connect to the Excel workbook", 1.0),
        ("The provided path is not valid", 1.0),
        ("DataSource.NotFound", 1.0)
    ],
    "QueryError": [
        ("OLE DB or ODBC error", 1.0),
        ("The key didn't match any rows in the table", 0.9),
        ("Formula.Firewall", 1.0),
        ("Expression.Error", 1.0),
        ("A circular dependency was detected", 1.0),
        ("Failed to save modifications to the server", 1.0),
        ("The column '{column_name}' does not exist", 0.9),
        ("Table '{table_name}' was not found", 0.9),
        ("The expression is not valid", 1.0),
        ("Invalid name for an object or column", 1.0),
        ("We cannot return a value of type", 1.0)
    ],
    "GatewayError": [
        ("The gateway is either not reachable or is offline", 1.0),
        ("The on-premises data gateway is not available", 1.0),
        ("DM_GWPipeline_Gateway_InvalidConnectionCredentials", 1.0),
        ("DM_GWPipeline_UnknownError", 1.0),
        ("Gateway is not accessible", 1.0),
        ("Gateway could not be reached", 1.0)
    ],
    "ModelError": [
        ("The model has been corrupted", 1.0),
        ("Object reference not set to an instance of an object", 1.0),
        ("Failed to process the model", 1.0),
        ("Invalid column name", 1.0),
        ("Cannot find table", 1.0),
        ("The object name '{object_name}' is not valid", 1.0),
        ("A relationship cannot be created", 1.0)
    ],
    "TimeoutError": [
        ("The operation has timed out", 1.0),
        ("A task was canceled", 1.0),
        ("The request channel timed out", 1.0),
        ("The query processing timed out", 1.0),
        ("The request took too long to complete", 1.0),
        ("Service timeout", 1.0)
    ],
    "AuthenticationError": [
        ("Access token has expired", 1.0),
        ("The identity token is invalid", 1.0),
        ("AADSTS700082", 1.0),
        ("AADSTS50126", 1.0),
        ("AADSTS50076", 1.0),
        ("AADSTS50173", 1.0),
        ("Invalid username or password", 1.0),
        ("Token validation failed", 1.0)
    ],
    "CapacityError": [
        ("The capacity limit has been exceeded", 1.0),
        ("Resource Governing", 1.0),
        ("Exceeded memory limit", 1.0),
        ("The result set of a query is too large", 1.0),
        ("Out of memory", 1.0),
        ("Exceeded row limit", 1.0)
    ],
    "ServiceError": [
        ("An internal error occurred in the server", 1.0),
        ("We're experiencing a problem on our end", 1.0),
        ("HTTP 500 Internal Server Error", 1.0),
        ("Service Unavailable (503)", 1.0)
    ],
    "PermissionsError": [
        ("User does not have access to the dataset", 1.0),
        ("You do not have permissions to refresh this dataset", 1.0),
        ("The specified user is not a member of the role", 1.0),
        ("Build permissions", 1.0)
    ],
    "RefreshError": [
        ("The refresh failed because of an unknown reason", 1.0),
        ("Data source kind is not supported", 1.0),
        (re.compile(r"Refresh of .* failed"), 1.0)
    ],
    "SchemaError": [
        (re.compile(r"Column '.*' in table '.*' cannot be found"), 1.0),
        ("Table schema changed", 1.0),
        ("The provided table has a different structure", 1.0)
    ],
    "DependencyError": [
        ("Failed to load dependencies", 1.0),
        ("A dependency on .* could not be resolved", 1.0)
    ],
    "TypeConversionError": [
        ("cannot be converted to the type", 1.0),
        ("DataFormat.Error", 1.0),
        ("Operation is not supported", 1.0),
        (re.compile(r"Cannot convert value '.*' to type .*"), 1.0),
        (re.compile(r"We couldn't parse the input provided as a .* value."), 1.0)
    ],
    "RetryError": [
        ("Retry attempts for failures while executing the refresh exceeded the retry limit", 1.0),
        ("Exceeded retry limit", 1.0),
        ("Too many failed attempts", 1.0)
    ]
}

# Localized error patterns (example: Hindi, Spanish)
LOCALIZED_PATTERNS = {
    "AuthenticationError": [
        ("प्रवेश टोकन की समय सीमा समाप्त हो गई", 1.0),  # Hindi
        ("El token de acceso ha expirado", 1.0)         # Spanish
    ]
}

# Merge localized patterns
for category, localized in LOCALIZED_PATTERNS.items():
    ERROR_PATTERNS.setdefault(category, []).extend(localized)


class SemanticModelError:
    """Base class for semantic model errors."""

    def __init__(self, message):
        self.message = message
        self.category = self.classify_error(message)

    def classify_error(self, message):
        message_lower = message.lower()
        best_match = ("UnknownError", 0)

        for category, patterns in ERROR_PATTERNS.items():
            for pattern_entry in patterns:
                weight = 1.0
                pattern = pattern_entry

                if isinstance(pattern_entry, tuple):
                    pattern, weight = pattern_entry

                if isinstance(pattern, re.Pattern):
                    if pattern.search(message) and weight > best_match[1]:
                        best_match = (category, weight)
                else:
                    pattern_lower = pattern.lower()
                    if pattern_lower in message_lower and weight > best_match[1]:
                        best_match = (category, weight)
                    else:
                        matches = difflib.get_close_matches(pattern_lower, [message_lower], n=1, cutoff=FUZZY_MATCH_THRESHOLD)
                        if matches and weight > best_match[1]:
                            best_match = (category, weight)

        return best_match[0]

    def __str__(self):
        return f"[{self.category}] {self.message}"


def get_error_category(error_message: str) -> str:
    """Classifies an error message into a known category."""
    error = SemanticModelError(error_message)
    return error.category


def is_known_error(error_message: str) -> bool:
    """Checks if an error message falls into a known category."""
    return get_error_category(error_message) != "UnknownError"


# For testing/debugging
if __name__ == "__main__":
    test_messages = [
        "Login failed for user 'readonly_user'",
        "The operation has timed out",
        "AADSTS700082: The refresh token has expired due to inactivity.",
        "Unknown issue in the matrix layer",
        "Column 'Amount for What-if' in table 'T - Revenue Split' cannot be found or may not be used in this expression.",
        "Column 'Amount' in table 'T - Cost Split' cannot be found or may not be used in this expression.",
        "Refresh of 'MyDataset' failed",
        "Cannot find table 'M - User Choice Master'. Table: % Calculations.",
        "DataFormat.Error: We couldn't convert to Number.",
        "We cannot return a value of type Table in this context.",
        "DataSource.NotFound: The file was not found.",
        "Cannot convert value 'NA' to type Number.",
        "DataFormat.Error: We couldn't parse the input provided as a Date value.",
        "Retry attempts for failures while executing the refresh exceeded the retry limit"
    ]

    for msg in test_messages:
        err = SemanticModelError(msg)
        print(err)
