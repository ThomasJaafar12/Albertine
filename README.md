# Albertine

Das_dash v1 is a Streamlit workflow for:

- loading the default vaccination workbook or a user-uploaded replacement
- diagnosing the file before any export
- configuring a premium HTML template
- downloading an interactive Vaccinations dashboard as a `.html`

## Run

```powershell
python -m pip install -r requirements.txt
streamlit run app.py
```

## Tests

```powershell
python -m unittest discover -s tests -v
```
