# EWG Return Tracker – Streamlit app

```bash
pip install -r requirements.txt
streamlit run app.py
```

Files: `app.py` (UI), `update_tracker.py` (merge logic, also usable as a CLI), `test_idempotent.py`.

Daily use: upload tracker + daily Graas export → leave "Preview only" ticked to check the numbers →
untick it and run again → download the updated tracker and the daily summary.

Optional password: create `.streamlit/secrets.toml` with `APP_PASSWORD = "your-password"`.
Do not deploy publicly without it – the tracker contains order data.
