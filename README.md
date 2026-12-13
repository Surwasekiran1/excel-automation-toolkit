# Excel Automation Toolkit

![Workbook Merge Studio: Clean rows, combine sheets, and export one workbook.](assets/workbook-merge-studio.svg)

[![Open live Streamlit demo](https://img.shields.io/badge/Live_demo-Workbook_Merge_Studio-166534)](https://excel-automation-toolkit-ks.streamlit.app/)
[![CI](https://github.com/Surwasekiran1/excel-automation-toolkit/actions/workflows/ci.yml/badge.svg)](https://github.com/Surwasekiran1/excel-automation-toolkit/actions/workflows/ci.yml)
[![MIT License](https://img.shields.io/badge/License-MIT-475569)](LICENSE)

**[Try the live app](https://excel-automation-toolkit-ks.streamlit.app/)** · [Developer portfolio](https://surwasekiran1.github.io/developer-portfolio/)

Combine matching Excel workbooks, review what was removed, and export a single clean XLSX. The app is designed for repeatable cleanup, such as consolidating exports that share a header row.

## The workflow

| Step | What you do | What you get |
| --- | --- | --- |
| **01 / Add** | Upload one or more `.xlsx` files, or select the built-in sample | Matching headers checked against each active worksheet |
| **02 / Review** | Inspect the result summary | Workbook count, unique rows, and duplicate or empty rows removed |
| **03 / Export** | Download the cleaned workbook | Values in a new **Combined** sheet, without formulas or formatting |

The built-in sample should produce **3 unique rows** and **1 removed row**, with no upload required.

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

See [CONTRIBUTING.md](CONTRIBUTING.md).

## Explore the projects

- [data-annotation-toolkit demo](https://data-annotation-toolkit-ks.streamlit.app/) · [Source](https://github.com/Surwasekiran1/data-annotation-toolkit)
- [ai-toolkit demo](https://ai-toolkit-ks.streamlit.app/) · [Source](https://github.com/Surwasekiran1/ai-toolkit)
- [excel-automation-toolkit demo](https://excel-automation-toolkit-ks.streamlit.app/) · [Source](https://github.com/Surwasekiran1/excel-automation-toolkit)
- [developer-portfolio demo](https://surwasekiran1.github.io/developer-portfolio/) · [Source](https://github.com/Surwasekiran1/developer-portfolio)

## Project maintenance

- [MIT license](LICENSE)
- [Contribution guide](CONTRIBUTING.md)
- [Changelog](CHANGELOG.md)
- [Report a bug or request a feature](https://github.com/Surwasekiran1/excel-automation-toolkit/issues/new/choose)

Version 2.0.0 is planned; see the changelog for current scope. No external developer programme affiliation is claimed.
