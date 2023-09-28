import base64
from io import BytesIO, StringIO

import pandas as pd
import plotly.express as px
import plotly.graph_objs as go
import plotly.io as pio
import plotly.offline as pyo
from docx import Document
from docx.shared import Inches, Pt
from jinja2 import Template

from gptfunc import gpt_summarize

# Create a custom theme
custom_template = go.layout.Template()

# Set the background color to white
custom_template.layout.plot_bgcolor = "rgb(255, 255, 255)"

# Set the default theme to the custom theme
pio.templates["custom_theme"] = custom_template
pio.templates.default = "custom_theme"


def doctable(df, title, hcols, fcols, summary):
    for i, col in enumerate(hcols):
        # df[col].fillna(method="ffill", inplace=True)
        df[col].ffill(inplace=True)

    df = df.fillna("")
    tb = df.groupby(hcols, sort=False).size().reset_index(name="总数")

    fig = px.pie(tb, values="总数", names=hcols[0], title="问题统计")
    fig.update_traces(textposition="inside", textinfo="label+value+percent")

    # Set the font for the graph
    fig.update_layout(
        font=dict(family="Noto Sans SC"), plot_bgcolor="white", paper_bgcolor="white"
    )

    df3 = df.groupby(hcols)[fcols].agg(list).reset_index()
    document = Document()

    # Set up the document styles
    style = document.styles["Normal"]
    font = style.font
    font.name = "Arial"
    font.size = Pt(11)

    # Add the title
    document.add_heading(title, 0)

    # Add summary
    document.add_heading("概述", 1)
    for key, value in summary.items():
        document.add_paragraph(f"{key}: {value}")

    # Add the summary table
    document.add_heading("问题统计", 1)

    table = document.add_table(tb.shape[0] + 1, tb.shape[1])
    table.style = "Table Grid"

    for j in range(tb.shape[-1]):
        table.cell(0, j).text = tb.columns[j]

    for i in range(tb.shape[0]):
        for j in range(tb.shape[-1]):
            table.cell(i + 1, j).text = str(tb.values[i, j])

    # Save the pie chart as an in-memory binary stream
    chart_stream = BytesIO()
    fig.write_image(chart_stream, format="png", width=800, height=600)
    chart_stream.seek(0)

    # Insert the pie chart image into the document
    document.add_picture(
        chart_stream, width=Inches(6), height=Inches(4)
    )  # Adjust the width as needed

    # Add the total
    document.add_paragraph()
    document.add_paragraph("总数: " + str(len(df)))

    # Add the listing section
    document.add_page_break()
    document.add_heading("问题列表", 1)

    count = 1
    for index, row in df3.iterrows():
        for i, col in enumerate(hcols):
            head = col + " " + str(row[col])
            document.add_heading(head, 2)
        lastlv = 2
        item_num = len(row[fcols[0]])
        for j in range(item_num):
            document.add_heading("No: " + str(count), lastlv + 1)
            count += 1
            for k, colm in enumerate(fcols):
                document.add_heading(colm, lastlv + 2)
                document.add_paragraph(str(row[colm][j]))
        document.add_page_break()
    return document, fig


def download_word_link(object_to_download, download_filename, download_link_text):
    # create buffer
    buffer = BytesIO()
    object_to_download.save(buffer)
    buffer.seek(0)
    # create base64
    b64 = base64.b64encode(buffer.read()).decode()
    return f'<a href="data:file/txt;base64,{b64}" download="{download_filename}">{download_link_text}</a>'


def download_svg_link(fig, download_filename, download_link_text):
    # create buffer
    buffer = BytesIO()
    # convert to svg
    fig.write_image(buffer, format="svg")
    buffer.seek(0)
    # create base64
    # retrieve svg
    svg = buffer.getvalue()
    b64 = base64.b64encode(svg).decode()
    # create html
    return f'<a href="data:image/svg+xml;base64,{b64}" download="{download_filename}">{download_link_text}</a>'


def doctable_to_html(df, title, hcols, fcols, summary):
    for _i, col in enumerate(hcols):
        # df[col].fillna(method="ffill", inplace=True)
        df[col].ffill(inplace=True)

    df = df.fillna("")
    tb = df.groupby(hcols, sort=False).size().reset_index(name="总数")
    fig = px.pie(tb, values="总数", names=hcols[0], title="问题统计")
    fig.update_traces(textposition="inside", textinfo="label+value+percent")
    fig.update_layout(plot_bgcolor="white", paper_bgcolor="white")

    df3 = df.groupby(hcols)[fcols].agg(list).reset_index()

    html_template = """
    <!DOCTYPE html>
    <html>
    <head>
        <title>{{ title }}</title>
        <meta charset="UTF-8">
        <script src="https://cdn.plot.ly/plotly-latest.min.js"></script>
        <style>
            body {
                font-family: Arial, sans-serif;
                margin: 40px;
            }
            table {
                border-collapse: collapse;
                width: 100%;
                margin-bottom: 40px;
            }
            th, td {
                border: 1px solid #ccc;
                padding: 8px;
                text-align: left;
            }
            th {
                background-color: #f2f2f2;
                font-weight: bold;
            }
            h1, h2, h3, h4, h5 {
                margin-top: 30px;
                margin-bottom: 10px;
            }
        </style>
    </head>
    <body>
        <h1>{{ title }}</h1>
        <h2>概述</h2>

        {% for key, value in summary.items() %}
            <p><strong>{{ key }}</strong></p>
            <p>{{ value }}</p>
        {% endfor %}

                <h2>问题统计</h2>

        <table>
            <tr>
                {% for column in columns %}
                    <th>{{ column }}</th>
                {% endfor %}
            </tr>
            {% for _, row in rows.iterrows() %}
                <tr>
                    {% for value in row %}
                        <td>{{ value }}</td>
                    {% endfor %}
                </tr>
            {% endfor %}
        </table>
        <h3>总数: {{ total }}</h3>
        {{ graph|safe }}
        <h2>问题列表</h2>
        {% for _, row in df3.iterrows() %}
            {% for col in hcols %}
                <h3>{{ col }} {{ row[col] }}</h3>
            {% endfor %}
            {% for j in range(item_num) %}
                <h4>No: {{ loop.index0 + 1 }}</h4>
                {% for col in fcols %}
                    <h5>{{ col }}</h5>
                    <p>{{ row[col][j] }}</p>
                {% endfor %}
            {% endfor %}
        {% endfor %}
    </body>
    </html>
    """

    template = Template(html_template)
    html_string = StringIO()
    total = len(df)
    graph = pyo.plot(fig, output_type="div", include_plotlyjs=False)

    html_string.write(
        template.render(
            title=title,
            columns=tb.columns,
            rows=tb,
            total=total,
            graph=graph,
            df3=df3,
            hcols=hcols,
            fcols=fcols,
            item_num=len(df3[fcols[0]].iloc[0]),
            summary=summary,
        )
    )

    return html_string.getvalue()


# geneate text list from dataframe based on the column name
def gen_text_list(df, colname, textcolname):
    # df[colname].fillna(method="ffill", inplace=True)
    df[colname].ffill(inplace=True)
    df = df.fillna("")
    # get uniqute columne value list
    col_list = df[colname].unique().tolist()
    # result dict
    result = {}
    # get value list by column value
    for col in col_list:
        txtls = df[df[colname] == col][textcolname].tolist()
        result[col] = "\n".join(txtls)
    return result

    # genearte summary table from dataframe based on the column name


def gen_summary_table(df, colname, textcolname, model_name="gpt-35-turbo"):
    # get summary dict
    summary_list = gen_text_list(df, colname, textcolname)
    # result dict
    result = {}
    # get summary by summary dict
    for key, value in summary_list.items():
        result[key] = gpt_summarize(value, model_name=model_name)
        # result[key] = value
    # get first item
    # first_item = list(result.keys())[0]
    # # get first item value
    # first_item_value = result[first_item]
    # sum = gpt_summarize(first_item_value)
    # result[first_item] = sum
    return result
