import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from checkreport import (
    doctable,
    doctable_to_html,
    download_svg_link,
    download_word_link,
    gen_summary_table,
)


def main():
    st.subheader("Convert Table to Word")
    # initialize summary table
    if "summary_table" not in st.session_state:
        st.session_state.summary_table = {}

    # upload excel file
    file = st.file_uploader("Upload excel file", type=["xlsx"])
    if file is not None:
        # get sheet names list from excel file
        xls = pd.ExcelFile(file)
        sheets = xls.sheet_names
        # choose sheet name and click button
        sheet_name = st.selectbox("Choose sheetname", sheets)
        # choose header row number and click button
        header_row = st.number_input(
            "Choose header row", min_value=0, max_value=10, value=0
        )

        df = pd.read_excel(file, header=header_row, sheet_name=sheet_name)
        st.write(df.astype(str))

        cols = df.columns

        # select section column
        hcols = st.sidebar.multiselect("Section column", cols)

        # select content columns
        dcols = st.sidebar.multiselect("Content column", cols)

        # if no column is selected in section column or content column, show error
        if len(hcols) == 0 or len(dcols) == 0:
            st.sidebar.error("Please select at least one column in section and content")
            return

        task = st.sidebar.radio("Task", ["Generate summary table", "Generate report"])
        if task == "Generate summary table":
            model_name = st.sidebar.selectbox(
                "选择模型", ["gpt-35-turbo", "gpt-35-turbo-16k", "gpt-4", "gpt-4-32k"]
            )
            # click button to generate summary table
            if st.sidebar.button("Generate summary table"):
                summary_table = gen_summary_table(df, hcols[0], dcols[0], model_name)
                # st.write(summary_table)
                st.session_state.summary_table = summary_table
                # display the table dict by key and value
                for key, value in summary_table.items():
                    st.markdown(f"**{key}**")
                    st.write(value)

        elif task == "Generate report":
            # input title
            title = st.sidebar.text_input("Title")

            # click button to generate html
            if st.sidebar.button("Generate html"):
                # get summary table
                summary_table = st.session_state.summary_table
                # st.write(summary_table)
                html_content = doctable_to_html(df, title, hcols, dcols, summary_table)
                components.html(html_content, height=600, scrolling=True)

            # click button to generate docx
            if st.sidebar.button("Generate report"):
                # get summary table
                summary_table = st.session_state.summary_table
                document, fig = doctable(df, title, hcols, dcols, summary_table)
                # download docx document
                filelink = download_word_link(
                    document, "table2doc.docx", "Download docx"
                )
                st.sidebar.markdown(filelink, unsafe_allow_html=True)
                # show figure
                svglink = download_svg_link(fig, "graph.svg", "Download svg")
                st.sidebar.markdown(svglink, unsafe_allow_html=True)
    else:
        st.error("Please upload an excel file")


if __name__ == "__main__":
    main()
