import base64
from io import BytesIO
import pandas as pd
import plotly.express as px
import plotly.graph_objs as go
import plotly.io as pio
from docx import Document
from docx.shared import Inches

from gptfunc import gpt_summarize

# Create a custom theme
custom_template = go.layout.Template()

# Set the background color to white
custom_template.layout.plot_bgcolor = "rgb(255, 255, 255)"

# Set the default theme to the custom theme
pio.templates["custom_theme"] = custom_template
pio.templates.default = "custom_theme"


def doctable(df, title, hcols, fcols):
    for i, col in enumerate(hcols):
        df[col].fillna(method="ffill", inplace=True)

    # df fillna
    df = df.fillna("")
    tb = df.groupby(hcols, sort=False).size().reset_index(name="Sum")
    # create picture
    fig = px.pie(tb, values="Sum", names=hcols[0], title="Graph")
    fig.update_traces(textposition="inside", textinfo="label+value+percent")

    df3 = df.groupby(hcols)[fcols].agg(list).reset_index()
    document = Document()
    document.add_heading(title, 0)

    document.add_heading("Table", 1)

    table = document.add_table(tb.shape[0] + 1, tb.shape[1])

    for j in range(tb.shape[-1]):
        table.cell(0, j).text = tb.columns[j]

    for i in range(tb.shape[0]):
        for j in range(tb.shape[-1]):
            table.cell(i + 1, j).text = str(tb.values[i, j])

    # Save the pie chart as an image file
    fig.write_image("chart.png")

    # Insert the pie chart image into the document
    document.add_picture("chart.png", width=Inches(4))  # Adjust the width as needed

    document.add_paragraph()
    document.add_paragraph("Total: " + str(len(df)))

    document.add_page_break()
    document.add_heading("Listing", 1)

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


from io import StringIO

import plotly.express as px
import plotly.offline as pyo
from jinja2 import Template


def doctable_to_html(df, title, hcols, fcols):
    for _i, col in enumerate(hcols):
        df[col].fillna(method="ffill", inplace=True)

    df = df.fillna("")
    tb = df.groupby(hcols, sort=False).size().reset_index(name="Sum")
    fig = px.pie(tb, values="Sum", names=hcols[0], title="Graph")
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
    </head>
    <body>
        <h1>{{ title }}</h1>
        <h2>Table</h2>
        <table border="1">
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
        <h3>Total: {{ total }}</h3>
        <h2>Graph</h2>
        {{ graph|safe }}
        <h2>Listing</h2>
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
        )
    )

    return html_string.getvalue()


# geneate text list from dataframe based on the column name
def gen_text_list(df, colname, textcolname):
    df[colname].fillna(method="ffill", inplace=True)
    df = df.fillna("")
    # get uniqute columne value list
    col_list = df[colname].unique().tolist()
    # result dict
    result = {}
    # get value list by column value
    for col in col_list:
        txtls = df[df[colname] == col][textcolname].tolist()
        result[col] = '\n'.join(txtls)
    return result

    # genearte summary table from dataframe based on the column name


def gen_summary_table(df, colname, textcolname):
    # get summary dict
    summary_list = gen_text_list(df, colname, textcolname)
    # result dict
    result = {}
    # get summary by summary dict
    for key, value in summary_list.items():
        result[key] = gpt_summarize(value)
    # get first item
    # first_item = list(result.keys())[0]
    # # get first item value
    # first_item_value = result[first_item]
    # sum = gpt_summarize(first_item_value)

    return result
