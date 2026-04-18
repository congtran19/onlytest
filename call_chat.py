from onlytest.services.chat_client import *  # noqa: F403

if __name__ == "__main__":
    result = call_chat_run(  # type: ignore[name-defined]
        input_text="Hướng dẫn đổi mật khẩu ?",
        session_id="test_session_001",
    )
    print(result)
