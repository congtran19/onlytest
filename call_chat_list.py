from onlytest.services.excel_runner import *  # noqa: F403

if __name__ == "__main__":
    result_df = run_questions_from_excel(  # type: ignore[name-defined]
        input_excel_path="test1.xlsx",
        output_excel_path="chat_test_result.xlsx",
        data_type="HDSD",
        category="HOÁ ĐƠN ĐẦU RA",
        tester="ÁC QUỶ TESTER",
    )
    print(f"Da tao file: chat_test_result.xlsx ({len(result_df)} dong)")
