# Contributing

Thank you for helping. Issues and pull requests are welcome in English or Arabic.

- **A check is wrong or missing, or an OTCC link looks off:** open an issue with the asset row (made up or with names
  removed) and what you expected. Never post a real register: it describes a real site.
- **Better wording or Arabic:** edit `data/register.yaml`, `data/field-guide.yaml` or `data/glossary.yaml`.
- **A new device role, manufacturer, model or list value:** add it in `data/register.yaml`, `data/roles.yaml` or
  `data/catalogue.yaml`, then rebuild.

After any change:

```bash
pip install -r requirements-dev.txt && npm ci
python tools/build_kit.py
pytest -q
python tests/check_with_libreoffice.py   # needs LibreOffice
```

Commit the rebuilt files in `kit/` and `examples/` with your change; CI fails if they are out of date.

The checks live in three places that must agree: the Excel formulas (`tools/build_kit.py`), Python (`tools/checks.py`)
and the viewer page (`tools/web/app.js`). The tests compare them.
