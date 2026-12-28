# Turning a request into a spec

Paste this file and your request into any AI assistant. No paid API is needed.
You can also copy a file from `specs/` and edit it by hand.

---

Convert the request into one JSON object in exactly the format below. Return only the JSON.

Rules

1. `part_type` is `l_bracket` and `units` is `in`. Convert millimetres to inches and say so in `source`.
2. Give every input a `status`:
   - `confirmed`: the request states the value.
   - `estimated`: taken from a named table or rule. Name it in `source`.
   - `guessed`: anything else.
3. Never mark a value `confirmed` if the request does not state it.
4. Do not leave out an input. If it is missing from the request, give your best value and mark it `guessed`.
5. `base_length` runs along the bend. `base_width` is the outside width across the bend. `flange_length` is measured from the inside corner.

```json
{
  "part_id": "L-001",
  "part_type": "l_bracket",
  "units": "in",
  "request": "the original request, in plain words, without double quotes",
  "base_length": {"value": 10, "status": "confirmed", "source": "stated in request"},
  "base_width": {"value": 6, "status": "confirmed", "source": "stated in request"},
  "thickness": {"value": 0.0625, "status": "confirmed", "source": "stated in request"},
  "inside_radius": {"value": 0.0625, "status": "confirmed", "source": "stated in request"},
  "k_factor": {"value": 0.44, "status": "estimated", "source": "example shop value"},
  "flange_length": {"value": 2, "status": "confirmed", "source": "stated in request"},
  "bend_angle": {"value": 90, "status": "confirmed", "source": "stated in request"}
}
```
