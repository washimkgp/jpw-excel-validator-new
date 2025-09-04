import tempfile
import io
import yaml
import pandas as pd
import streamlit as st

from jpw_excel_validator import JPWValidator, DEFAULT_CONFIG

st.set_page_config(page_title="JPW Excel Validator (JPW Sheet Names)", page_icon="✅", layout="wide")
st.title("JPW Excel Validator")
st.caption("Validates weekly 5-sheet JPW files (Merchants, Partners, PartnerMerchantMapping, Lead, Leadpartnermapping).")

# Apply default sheet-name overrides for JPW
OVERRIDES = {
    "sheets": {
        "merchant": {"name": "Merchants"},
        "partner": {"name": "Partners"},
        "lead": {"name": "Lead"},
        "merchant_partner_map": {"name": "PartnerMerchantMapping"},
        "lead_partner_map": {"name": "Leadpartnermapping"},
    }
}

def merge_overrides(base, patch):
    out = base.copy()
    for k, v in patch.items():
        if isinstance(v, dict) and k in out and isinstance(out[k], dict):
            out[k] = merge_overrides(out[k], v)
        else:
            out[k] = v
    return out

BASE_CONFIG = merge_overrides(DEFAULT_CONFIG, OVERRIDES)

with st.expander("What this checks (SOP)", expanded=False):
    st.markdown("""
1. **Avoid Duplicacy** for Mobile/User ID per entity sheet (Lead/Partners/Merchants).  
2. **Enforce Partner–Lead mapping** (Lead & Partner exist).  
3. **Enforce Partner–Merchant mapping** (Merchant & Partner exist).  
4. **Validate formats** (no `NA`, `N/A`, lone `#`, or `@` placeholders in non-email fields).  
5. **No spaces** in key fields (Phone/Mobile, User ID, Job Role Code).  
6. **Action** only in {Addition, Deletion, Updation} or **blank**.  
7. **Mandatory** fields: Name, User ID, Job Role Code, Mobile/Phone; IDs in mapping sheets. (Email & Action may be blank.)  
8. **No swapping** of POA Type/Number; Aadhaar (12 digits) & PAN (AAAAA9999A) hints.
""")

excel_file = st.file_uploader("Upload the 5-sheet JPW Excel file", type=["xlsx", "xlsm"], accept_multiple_files=False)
config_file = st.file_uploader("Optional: Upload extra YAML config (to customize further)", type=["yml", "yaml"], accept_multiple_files=False)

run_btn = st.button("Validate Now ✅", use_container_width=True, type="primary")

def load_config():
    base = BASE_CONFIG
    if config_file is not None:
        try:
            cfg = yaml.safe_load(config_file.getvalue()) or {}
            # deep merge
            def deep_merge(a, b):
                if isinstance(a, dict) and isinstance(b, dict):
                    out = dict(a)
                    for k, v in b.items():
                        out[k] = deep_merge(out.get(k), v)
                    return out
                return b if b is not None else a
            base = deep_merge(base, cfg)
        except Exception as e:
            st.error(f"Failed to read YAML config: {e}")
    return base

if run_btn:
    if excel_file is None:
        st.error("Please upload an Excel file first.")
        st.stop()

    with st.spinner("Validating..."):
        try:
            config = load_config()

            with tempfile.TemporaryDirectory() as tmpd:
                in_path = f"{tmpd}/input.xlsx"
                out_path = f"{tmpd}/validated_output.xlsx"
                with open(in_path, "wb") as f:
                    f.write(excel_file.getvalue())

                validator = JPWValidator(config=config)
                validator.run(infile=in_path, outfile=out_path)

                with open(out_path, "rb") as f:
                    out_bytes = f.read()

                err_count = sum(1 for e in validator.errors if e.severity == "ERROR")
                warn_count = sum(1 for e in validator.errors if e.severity == "WARNING")

            st.success(f"Validation complete. Errors: {err_count}, Warnings: {warn_count}")

            st.download_button(
                label="⬇️ Download Validated Excel",
                data=out_bytes,
                file_name="JPW_Validated_Output.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

            try:
                with io.BytesIO(out_bytes) as bio:
                    xls = pd.ExcelFile(bio)
                    if "Error Summary" in xls.sheet_names:
                        df_err = xls.parse("Error Summary")
                        st.subheader("Error Summary (preview)")
                        st.dataframe(df_err, use_container_width=True, height=400)
                    else:
                        st.info("No 'Error Summary' sheet found (no issues).")
            except Exception as e:
                st.warning(f"Couldn't preview Error Summary: {e}")

        except Exception as e:
            st.error(f"Validation failed: {e}")
            st.stop()

st.markdown("---")
st.caption("Using JPW sheet names by default. You can still upload a YAML to customize columns/types.")
