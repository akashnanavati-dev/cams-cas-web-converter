import streamlit as st
import tempfile
import os
import pandas as pd

import casparser

from CAMS_CAS_To_Excel_App import CAMSCASConverter


st.set_page_config(
    page_title="CAMS CAS Converter",
    layout="wide"
)


st.title("CAMS CAS → Professional Portfolio Excel")

st.write(
    "Upload CAMS CAS PDF and generate formatted Excel portfolio report"
)


uploaded = st.file_uploader(
    "Upload CAMS CAS PDF",
    type=["pdf"]
)


password = st.text_input(
    "PDF Password (leave blank if none)",
    type="password"
)


if uploaded:

    st.success(f"Selected: {uploaded.name}")


    if st.button("Generate Professional Excel"):

        with st.spinner("Parsing CAS PDF and generating Excel..."):

            try:

                # Create temporary PDF
                temp_pdf = tempfile.NamedTemporaryFile(
                    delete=False,
                    suffix=".pdf"
                )

                temp_pdf.write(
                    uploaded.read()
                )

                temp_pdf.close()


                # Create converter object without Tkinter
                converter = CAMSCASConverter.__new__(
                    CAMSCASConverter
                )


                # IMPORTANT:
                # Keep original filename for date range extraction
                converter.file = uploaded.name


                # Read PDF using temp path
                data = casparser.read_cas_pdf(
                    temp_pdf.name,
                    password=password.strip() or None
                )


                # Build all sheets
                frames = converter.build_dataframes(data)


                output_file = "CAMS_CAS_Professional_Portfolio.xlsx"


                # Write Excel
                with pd.ExcelWriter(
                    output_file,
                    engine="openpyxl"
                ) as writer:

                    for sheet_name, df in frames.items():

                        df.to_excel(
                            writer,
                            sheet_name=sheet_name,
                            index=False
                        )


                # Apply formatting
                converter.format_excel(
                    output_file
                )


                # Download button
                with open(
                    output_file,
                    "rb"
                ) as file:

                    st.download_button(
                        label="Download Excel",
                        data=file,
                        file_name=output_file,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )


                st.success(
                    "Excel generated successfully!"
                )


            except Exception as e:

                st.error(
                    f"Failed:\n\n{e}"
                )


            finally:

                try:
                    os.unlink(temp_pdf.name)
                except:
                    pass