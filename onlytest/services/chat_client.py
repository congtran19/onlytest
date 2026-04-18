import requests
import time 
from time import time 
BASE_URL = "http://10.100.140.70:8211"
ENDPOINT_PATH = "/test/chat_run"

DEFAULT_AGENT_ID = "pos_web_agent"
DEFAULT_USER_ID = "test_user_001"
DEFAULT_CATALOGUE = "hdsd chung"
DEFAULT_SERVICE = "ALL"

import logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def call_chat_run(
    input_text,
    session_id,
    agent_id=DEFAULT_AGENT_ID,
    user_id=DEFAULT_USER_ID,
    catalogue=DEFAULT_CATALOGUE,
    service=DEFAULT_SERVICE,
    base_url=BASE_URL,
):
    url = f"{base_url}{ENDPOINT_PATH}"
    payload = {
        "agent_id": agent_id,
        "input": input_text,
        "session_id": session_id,
        "user_id": user_id,
        "catalogue": catalogue,
        "service": service,
    }
    time_start = time()
    response = requests.post(url, json=payload, timeout=120)
    response.raise_for_status()
    time_end = time()
    respond_time = time_end - time_start
	#format respond_time to 2 decimal places
    respond_time = round(respond_time, 2)
    respond = response.json()
    respond["respond_time"] = respond_time
    logger.info(f"DONE 1 QUESTION, Respond time: {respond_time}")
    return respond


if __name__ == "__main__":
    result = call_chat_run(
        input_text="Hướng dẫn đổi mật khẩu ?",
        session_id="test_session_001",
    )
    print(result)
