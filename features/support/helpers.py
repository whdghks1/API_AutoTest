
import requests

def build_url(base_url: str, endpoint: str) -> str:
    if base_url.endswith('/'):
        base_url = base_url[:-1]
    if not endpoint.startswith('/'):
        endpoint = '/' + endpoint
    return base_url + endpoint

def get_json(url, headers=None, params=None, timeout=10):
    return requests.get(url, headers=headers, params=params, timeout=timeout)
