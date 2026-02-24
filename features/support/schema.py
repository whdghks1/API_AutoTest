
from jsonschema import validate

RECOMMEND_SCHEMA = {
  "type": "object",
  "properties": {
    "results": {"type": "array"}
  },
  "required": ["results"]
}

def validate_recommend_payload(payload: dict):
    validate(instance=payload, schema=RECOMMEND_SCHEMA)
