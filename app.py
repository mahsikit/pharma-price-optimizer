import streamlit as st
import pandas as pd
from pathlib import Path
import tempfile
import os

from drug_price_compare import run_pipeline, load_drugs

st.set_page_config(page_title="Drug Price Optimizer", layout="wide")

st.title("Generic Drug Price Optimizer")

st.markdown("""
Upload your `medicine.xlsx` file. The tool will automatically query the drug-regulatory database and fetch the latest pharmacy prices to find cheaper alternatives.
""")

uploaded_file = st.file_uploader("Upload medicine.xlsx (Optional, uses default if empty)", type=["xlsx", "xls"])
top_n = st.slider("Process Top N Drugs (0 = All)", min_value=0, max_value=50, value=5)

target_path = None
if uploaded_file is None:
    default_path = Path("medicine.xlsx")
    if default_path.exists():
        st.info("No file uploaded. Using the default `medicine.xlsx` file from the server.")
        
        # Preview the data
        preview_count = top_n if top_n > 0 else 5
        default_drugs = load_drugs(default_path, preview_count)
        if default_drugs:
            st.markdown(f"### Default Medicine Preview (Top {preview_count} By Value)")
            preview_data = []
            for d in default_drugs:
                preview_data.append({
                    "Medicine Name": d["name"],
                    "Avg Price (Rp)": d["avg_price"],
                    "Total Value (Rp)": d["total_value"]
                })
            
            # Format the dataframe
            df = pd.DataFrame(preview_data)
            styled_df = df.style.format({
                "Avg Price (Rp)": "{:,.0f}",
                "Total Value (Rp)": "{:,.0f}"
            })
            st.dataframe(styled_df, use_container_width=True, hide_index=True)
            
        target_path = default_path
    else:
        st.warning("Please upload a file to begin.")
else:
    target_path = "temp"

if target_path:
    if st.button("Run Comparison Pipeline", type="primary"):
        if uploaded_file is not None:
            # Save uploaded file to temp path
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_in:
                tmp_in.write(uploaded_file.getvalue())
                target_path = Path(tmp_in.name)
            
        out_path = Path("streamlit_comparison_report.xlsx")
        
        # Setup UI elements for callbacks
        st.markdown("### Progress")
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        import threading
        from streamlit.runtime.scriptrunner import add_script_run_ctx, get_script_run_ctx
        
        ctx = get_script_run_ctx()
        ui_lock = threading.Lock()
        
        def progress_cb(i, total, drug_name):
            add_script_run_ctx(threading.current_thread(), ctx)
            with ui_lock:
                if total > 0:
                    progress_bar.progress((i) / total)
                
        def status_cb(msg):
            add_script_run_ctx(threading.current_thread(), ctx)
            with ui_lock:
                status_text.text(msg)
            
        # Run pipeline
        with st.spinner("Initializing..."):
            results, skipped = run_pipeline(
                input_path=target_path, 
                output_path=out_path, 
                top_n=top_n, 
                progress_callback=progress_cb, 
                status_callback=status_cb
            )
            
        progress_bar.progress(1.0)
        status_text.text("Done!")
        
        # Save to session state
        st.session_state["results"] = results
        st.session_state["skipped"] = skipped
        st.session_state["out_path"] = str(out_path)
        
    if "results" in st.session_state:
        results = st.session_state["results"]
        skipped = st.session_state["skipped"]
        out_path = st.session_state["out_path"]
        
        st.success(f"Processed {len(results)} drugs successfully. ({len(skipped)} skipped)")
        
        # Display data in a biz-friendly format
        if results:
            st.markdown("### 📊 Executive Summary Dashboard")
            st.markdown("Here are the top alternatives found for your uploaded medicines. Drugs with positive savings are highlighted in green.")
            
            for r in results:
                with st.expander(f"💊 {r['drug_name']} (Our Price: Rp {r['our_per_unit_price']:,} / unit)", expanded=True):
                    
                    composition = r.get("composition", "Unknown")
                    st.caption(f"**Active Ingredients:** {composition}")
                    
                    pack_size = r.get("pack_size", 1)
                    pack_source = r.get("pack_source", "Unknown")
                    st.caption(f"**Unit Price Assumption:** Calculated based on **{pack_size} units per pack** *(Source: {pack_source})*.")
                    
                    hits = r.get("absolute_top5", [])
                    if not hits:
                        st.warning("No pharmacy alternatives found for this medicine.")
                        continue
                    
                    # Create a mini dataframe for this specific drug
                    drug_data = []
                    for h in hits:
                        price = h.get("price")
                        savings = r["our_per_unit_price"] - price if r["our_per_unit_price"] and price else 0
                        savings_pct = (savings / r["our_per_unit_price"]) * 100 if r["our_per_unit_price"] and price else 0
                        
                        drug_data.append({
                            "Generic Substitute": h.get("drugdb_sub_name", ""),
                            "Pharmacy Product": h.get("name", "-"),
                            "Store": h.get("source", "-"),
                            "Price (Rp)": price if price else 0,
                            "Savings (Rp)": round(savings) if savings else 0,
                            "Savings (%)": round(savings_pct, 1) if savings else 0.0,
                            "Link": h.get("url", "")
                        })
                        
                    df = pd.DataFrame(drug_data)
                    
                    # Style the dataframe to highlight rows with positive savings
                    def highlight_savings(row):
                        if row["Savings (Rp)"] > 0:
                            return ['background-color: #d4edda; color: #155724'] * len(row)
                        return [''] * len(row)
                        
                    styled_df = df.style.apply(highlight_savings, axis=1).format({
                        "Price (Rp)": "{:,.0f}",
                        "Savings (Rp)": "{:,.0f}",
                        "Savings (%)": "{:.1f}%"
                    })
                    
                    st.dataframe(
                        styled_df, 
                        use_container_width=True, 
                        hide_index=True,
                        column_config={
                            "Link": st.column_config.LinkColumn(
                                "Purchase Link", 
                                display_text="Buy Here"
                            )
                        }
                    )
            
            # Download button
            if os.path.exists(out_path):
                with open(out_path, "rb") as f:
                    st.download_button(
                        label="📥 Download Full Excel Report",
                        data=f,
                        file_name="comparison_report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
