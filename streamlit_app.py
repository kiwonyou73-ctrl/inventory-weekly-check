"""Streamlit Community Cloud 진입 파일.

Cloud는 기본으로 streamlit_app.py를 찾는다. 화면은 재고점검_앱.py에 있고, 여기서는 그 파일을 그대로 실행만 한다.
로컬에서는 python -m streamlit run 재고점검_앱.py 로 띄워도 같다.
"""
import runpy
from pathlib import Path

runpy.run_path(str(Path(__file__).resolve().parent / "재고점검_앱.py"), run_name="__main__")
