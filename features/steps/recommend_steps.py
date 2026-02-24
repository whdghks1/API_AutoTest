# features/steps/recommend_steps.py
from behave import given, when, then
from features.support.helpers import build_url, get_json
from features.support.schema import validate_recommend_payload

# 공통 헤더 보정


def _ensure_headers(context):
    headers = getattr(context, "headers", {}).copy()
    for k, v in context.default_headers.items():
        headers.setdefault(k, v)
    if "Accept" not in headers:
        headers["Accept"] = "application/json"
    context.headers = headers


def _parse_params_from_table(context):
    """
    context.table: 두 칼럼(key | value)
    - tier_names: 콤마/세미콜론 구분 → 항상 CSV 문자열로 변환
    """
    raw = {row.cells[0]: row.cells[1] for row in context.table.rows}

    # 기본값 보강
    raw.setdefault("sort", "5")
    raw.setdefault("page_size", "6")

    # tier_names 전처리 → 무조건 CSV
    tn = raw.get("tier_names")
    if tn is not None:
        # 콤마/세미콜론 → 리스트로 분리 후 다시 조인
        parts = [p.strip() for p in str(tn).replace(
            ";", ",").split(",") if p.strip()]
        raw["tier_names"] = ",".join(parts) if parts else ""

    return raw


# ------------------------
# Given Steps
# ------------------------
@given('the API base URL is configured')
def step_base_url_configured(context):
    assert context.base_url, "BASE_URL 설정이 필요합니다."


@given('I set header "{name}" to "{value}"')
def step_set_header(context, name, value):
    headers = getattr(context, "headers", {})
    headers[name] = value
    context.headers = headers


@given('I clear the Authorization header')
def step_clear_auth(context):
    headers = getattr(context, "headers", {})
    headers.pop("Authorization", None)
    context.headers = headers


# ------------------------
# When Steps
# ------------------------
@when('I GET "{endpoint}" with params:')
def step_get_with_params_colon(context, endpoint):
    """표에 파라미터가 붙는 경우 (콜론 버전)"""
    _ensure_headers(context)
    params = _parse_params_from_table(context)
    url = build_url(context.base_url, endpoint)
    resp = get_json(url, headers=context.headers,
                    params=params, timeout=context.timeout)
    context.last_response = resp
    try:
        context.last_json = resp.json()
    except Exception:
        context.last_json = None


@when('I GET "{endpoint}" with params')
def step_get_with_params_no_colon(context, endpoint):
    """표에 파라미터가 붙는 경우 (콜론 없는 버전)"""
    _ensure_headers(context)
    params = _parse_params_from_table(context)
    url = build_url(context.base_url, endpoint)
    resp = get_json(url, headers=context.headers,
                    params=params, timeout=context.timeout)
    context.last_response = resp
    try:
        context.last_json = resp.json()
    except Exception:
        context.last_json = None


# ------------------------
# Then Steps
# ------------------------
@then('the response status should be {status:d}')
def step_status_should_be(context, status):
    assert context.last_response, "응답이 없습니다."
    code = context.last_response.status_code
    assert code == status, f"예상 {status}, 실제 {code}: {context.last_response.text[:200]}"


@then('the response JSON should match the recommend schema')
def step_json_schema(context):
    assert context.last_json is not None, "JSON 응답이 아닙니다."
    validate_recommend_payload(context.last_json)


@then('"{key}" should be an array')
def step_key_should_be_array(context, key):
    assert context.last_json is not None, "JSON 응답이 아닙니다."
    assert isinstance(context.last_json.get(key), list), f"{key}는 배열이어야 합니다."


# ------------------------
# Helper: 필드 존재 확인
# ------------------------
def _exists_path_in_results(payload: dict, dotted: str) -> bool:
    if not isinstance(payload, dict):
        return False
    if "results" not in payload or not isinstance(payload["results"], list):
        return False

    if dotted.startswith("results[]."):
        subpath = dotted[len("results[]."):]
    else:
        subpath = dotted

    keys = subpath.split(".") if subpath else []

    for item in payload.get("results", []):
        cur = item
        ok = True
        for k in keys:
            if isinstance(cur, dict) and k in cur:
                cur = cur[k]
            else:
                ok = False
                break
        if ok and cur is not None:
            return True
    return False


@then('the field "{field_path}" should exist in at least one result item')
def step_field_exists(context, field_path):
    assert context.last_json is not None, "JSON 응답이 아닙니다."
    assert _exists_path_in_results(
        context.last_json, field_path), f"경로가 없거나 null 입니다: {field_path}"
