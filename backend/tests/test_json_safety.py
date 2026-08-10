import json
import math

import numpy as np
import pandas as pd

from app.services.json_safety import sanitize_for_json


def test_sanitize_for_json_handles_nested_pandas_and_numpy_values():
    payload = {
        "float_nan": math.nan,
        "float_inf": math.inf,
        "float_neg_inf": -math.inf,
        "numpy_nan": np.float64("nan"),
        "pandas_na": pd.NA,
        "pandas_nat": pd.NaT,
        "nested": [np.int64(7), {"rate": np.float64("inf")}],
        "frame": pd.DataFrame([{"count": np.float64("nan"), "sku": "A"}]),
    }
    clean = sanitize_for_json(payload)
    encoded = json.dumps(clean, allow_nan=False)
    assert json.loads(encoded) == {
        "float_nan": None,
        "float_inf": None,
        "float_neg_inf": None,
        "numpy_nan": None,
        "pandas_na": None,
        "pandas_nat": None,
        "nested": [7, {"rate": None}],
        "frame": [{"count": None, "sku": "A"}],
    }
