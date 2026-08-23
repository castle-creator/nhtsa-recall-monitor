from unittest.mock import Mock, patch

import requests
import api


success_response = Mock()
success_response.status_code = 200
success_response.raise_for_status.return_value = None

with patch(
    "api.requests.get",
    side_effect=[
        requests.Timeout("Simulated timeout"),
        success_response,
    ]
) as mock_get:

    with patch("api.time.sleep"):
        response = api.get_with_retry(
            "https://fake-url.test"
        )

    print("Number of GET calls: ", mock_get.call_count)
    print("Returned response: ", response)