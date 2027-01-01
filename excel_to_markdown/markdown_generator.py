# excel_to_markdown/markdown_generator.py
import pandas as pd


def _table_text(value):
    """Keep each spreadsheet cell in one Markdown row and column."""
    text = str(value).replace("|", r"\|")
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")


def dataframe_to_markdown(df):
    """
    Convert a pandas DataFrame to a Markdown table.

    Args:
        df (pd.DataFrame): The DataFrame to convert.

    Returns:
        str: Markdown-formatted table.
    """
    if df.empty:
        return ""
    # Generate the header row
    markdown = "| " + " | ".join(_table_text(col) for col in df.columns) + " |\n"
    # Generate the separator row
    markdown += "| " + " | ".join(["---"] * len(df.columns)) + " |\n"

    # Generate each data row
    for _, row in df.iterrows():
        row_values = [_table_text(cell) if pd.notnull(cell) else "" for cell in row]
        markdown += "| " + " | ".join(row_values) + " |\n"

    return markdown
