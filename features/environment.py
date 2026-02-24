
import os, re, time, yaml, pandas as pd
from dotenv import load_dotenv

STATUS_KR = {
    "passed": "PASS",
    "failed": "FAIL",
    "skipped": "SKIP",
    "untested": "N/T"
}

def _extract_tc_id(name: str) -> str:
    m = re.search(r"\[(TC-\d+)\]", name)
    return m.group(1).upper() if m else ""

def before_all(context):
    load_dotenv()
    cfg_path = os.path.join(os.path.dirname(__file__), "..", "config.yaml")
    context.config_yaml = {}
    if os.path.exists(cfg_path):
        import yaml as _yaml
        with open(cfg_path, "r", encoding="utf-8") as f:
            context.config_yaml = _yaml.safe_load(f) or {}

    context.base_url = os.getenv("BASE_URL", context.config_yaml.get("base_url", ""))
    context.timeout = int(os.getenv("TIMEOUT_SECONDS", context.config_yaml.get("timeout_seconds", 10)))
    context.default_headers = context.config_yaml.get("default_headers", {}).copy()
    token = os.getenv("API_TOKEN", "").strip()
    if token:
        context.default_headers["Authorization"] = f"Bearer {token}"

    context._results = []

def before_scenario(context, scenario):
    context._scenario_start = time.time()
    context.headers = {}
    context.last_response = None
    context.last_json = None
    context._step_fail = None

def after_step(context, step):
    if step.status == "failed" and context._step_fail is None:
        context._step_fail = f"{step.keyword}{step.name}"

def after_scenario(context, scenario):
    import math
    duration = round(time.time() - context._scenario_start, 3)
    status = getattr(scenario.status, "name", str(scenario.status)).lower()
    status_kr = STATUS_KR.get(status, status)
    tc_id = _extract_tc_id(scenario.name)

    row = {
        "TC_ID": tc_id,
        "시나리오": scenario.name,
        "상태": status_kr,
        "소요시간(초)": duration,
        "태그": ",".join(sorted([t for t in scenario.effective_tags])),
        "실패스텝": context._step_fail or ""
    }
    context._results.append(row)

def after_all(context):
    if not context._results:
        return
    df = pd.DataFrame(context._results)
    out_dir = os.path.join(os.path.dirname(__file__), "..", "reports")
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, "behave_results.xlsx")
    df.to_excel(out_path, index=False)
    print(f"엑셀 결과 파일 저장: {out_path}")
