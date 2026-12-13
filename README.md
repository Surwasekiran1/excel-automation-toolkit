# excel-automation-toolkit — Version 2

Merge first worksheets with matching headers, remove duplicates and blank rows, export XLSX. Values only; formulas and formatting are not retained.

## Run locally

Python 3.10+.

```sh
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Tests

Run `python -m unittest -v`.

## Deployment

Use Streamlit Community Cloud, select this repository, main branch and app.py. Free hosting is subject to limits. Do not upload confidential data or commit API keys.

## Contributing

Open issues with synthetic reproducible examples and submit tests with changes.
