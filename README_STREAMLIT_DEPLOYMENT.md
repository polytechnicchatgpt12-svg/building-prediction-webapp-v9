# Building Prediction Streamlit Web App - V6.1 Fixed

This package fixes the Streamlit errors:

- `Missing Submit Button` by using `st.form_submit_button()`.
- `StreamlitMixedNumericTypesError` by making all numeric widget values/min/step the same float type.

## Included files

- `app.py` - Streamlit dashboard
- `building_project_predictor.py` - uploaded prediction engine
- `D_Building_2000_prediction_dataset.xlsx` - workbook used by the predictor
- `requirements.txt` - Streamlit Cloud dependencies
- `university_logo.png` and `app_logo.png` - branding
- `.streamlit/config.toml` - theme

## Deploy

Upload all extracted files to a new GitHub repository, then create a new Streamlit app with main file path:

```text
app.py
```

Do not upload the zip file itself to GitHub. Upload the extracted files.
