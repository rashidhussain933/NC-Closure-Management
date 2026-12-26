# NC Closure Management

An early-stage open-source tool for tracking non-conformities (NCs) and third-party inspection (TPI) status.

## Features
- Import Excel or CSV registers and edit rows.
- View status counts and charts.
- Export updated Excel registers and draft Word/PDF reports.

## Run locally
Use Python 3.10 or later.

```sh
pip install -r requirements.txt
streamlit run app.py
```

The app starts with fictional sample data. Import files must contain these headers: NC ID, Location, Observation, NC Status, TPI Status, Corrective Action.

Edits are session-only; export before leaving. Reports are drafts, not inspection approvals. No company data should be committed to this public repository. PDF rendering currently uses standard fonts and may not support all scripts.

## Contributing
Report reproducible issues or propose improvements through GitHub Issues and pull requests. Use fictional data in examples.

## License
MIT (see LICENSE in the repository).
