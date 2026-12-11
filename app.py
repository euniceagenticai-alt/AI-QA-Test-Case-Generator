
import os
import io
import json
import re
import pandas as pd
import streamlit as st
import anthropic

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# --------------------------------------------------
# Application configuration
# --------------------------------------------------

st.set_page_config(
    page_title="AI Test Case Generator",
    page_icon="🧪",
    layout="wide"
)

MODEL_NAME = os.getenv("ANTHROPIC_MODEL", "claude-sonnet-5-5")

COLUMNS = [
    "TC ID",
    "Test Scenario",
    "Preconditions",
    "Test Steps",
    "Expected Result",
    "Result"
]


# --------------------------------------------------
# API configuration
# --------------------------------------------------

def get_api_key():
    api_key = os.getenv("ANTHROPIC_API_KEY")

    if not api_key:
        try:
            api_key = st.secrets.get("ANTHROPIC_API_KEY")
        except Exception:
            api_key = None

    if not api_key:
        raise ValueError(
            "Anthropic API key is not configured. "
            "Please configure ANTHROPIC_API_KEY."
        )

    return api_key


# --------------------------------------------------
# AI test case generation
# --------------------------------------------------

def generate_test_cases(requirement, number_of_cases, figma_url=None):

    client = anthropic.Anthropic(api_key=get_api_key())

    figma_note = (
        f"\nOptional Figma URL supplied: {figma_url}\n"
        "The URL is provided as a reference only. "
        "You do not have access to its design contents. "
        "Do not claim to have inspected the Figma design "
        "or invent details from it."
        if figma_url else
        "\nNo Figma URL was provided."
    )

    prompt = f"""
You are an experienced Software QA Engineer.

Analyze this software requirement:

{requirement}

{figma_note}

Generate exactly {number_of_cases} detailed manual test cases.

Cover applicable scenarios such as:
- Positive testing
- Negative testing
- Boundary testing
- Field validation
- Functional testing
- Error handling
- UI validation, only where supported by the requirement

Rules:
1. Generate sequential IDs starting from TC-001.
2. Provide clear and numbered test steps.
3. Expected results must be specific and testable.
4. Set Result to "Not Executed".
5. Do not invent unsupported application functionality.
6. Avoid duplicate test scenarios.
7. Return only a valid JSON array without Markdown.

Use exactly these JSON fields:
TC ID, Test Scenario, Preconditions, Test Steps,
Expected Result, Result.
"""

    response = client.messages.create(
        model=MODEL_NAME,
        max_tokens=12000,
        messages=[
            {"role": "user", "content": prompt}
        ]
    )

    response_text = response.content[0].text.strip()

    response_text = re.sub(
        r"^```(?:json)?\s*|\s*```$",
        "",
        response_text,
        flags=re.IGNORECASE
    )

    data = json.loads(response_text)

    if not isinstance(data, list) or len(data) != number_of_cases:
        raise ValueError("AI returned an unexpected number of test cases.")

    for index, case in enumerate(data, start=1):
        for column in COLUMNS:
            if column not in case:
                raise ValueError(f"Missing field: {column}")

        case["TC ID"] = f"TC-{index:03d}"
        case["Result"] = "Not Executed"

    return pd.DataFrame(data, columns=COLUMNS)


# --------------------------------------------------
# Excel generation
# --------------------------------------------------

def create_excel_file(dataframe):

    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(
            writer,
            index=False,
            sheet_name="Test Cases"
        )

    output.seek(0)

    workbook = load_workbook(output)
    worksheet = workbook["Test Cases"]

    header_fill = PatternFill(
        "solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )

    border_side = Side(
        style="thin",
        color="D9E2F3"
    )

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    widths = {
        "A": 14,
        "B": 42,
        "C": 42,
        "D": 60,
        "E": 60,
        "F": 18
    }

    for column, width in widths.items():
        worksheet.column_dimensions[column].width = width

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )
            cell.border = Border(bottom=border_side)

        max_lines = max(
            str(cell.value or "").count("\n") + 1
            for cell in row
        )

        worksheet.row_dimensions[row[0].row].height = min(
            max(35, max_lines * 18),
            180
        )

    worksheet.row_dimensions[1].height = 30
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    final_output = io.BytesIO()
    workbook.save(final_output)
    final_output.seek(0)

    return final_output


# --------------------------------------------------
# Frontend
# --------------------------------------------------

st.title("🧪 AI Test Case Generator")

st.markdown(
    "Generate professional QA test cases from your "
    "software requirements using Anthropic Claude."
)

st.divider()

st.subheader("1. Enter your software requirement")

requirement = st.text_area(
    "Requirement Description *",
    placeholder=(
        "Example: The application should allow users "
        "to log in using a valid username and password..."
    ),
    height=180
)

st.subheader("2. Optional design reference")

figma_url = st.text_input(
    "Figma Design URL (Optional)",
    placeholder="https://www.figma.com/design/..."
)

st.caption(
    "The current version records your Figma link but does not "
    "retrieve or inspect the design. Figma integration can be "
    "added separately."
)

st.subheader("3. Test case settings")

number_of_cases = st.slider(
    "Number of test cases",
    min_value=5,
    max_value=30,
    value=10
)

st.divider()

if st.button(
    "🚀 Generate Test Cases",
    type="primary",
    use_container_width=True
):

    if not requirement.strip():
        st.error("Please enter a software requirement.")

    elif figma_url and not re.match(
        r"^https://(www\.)?figma\.com/",
        figma_url.strip(),
        re.IGNORECASE
    ):
        st.error("Please enter a valid Figma URL or leave it empty.")

    else:
        try:
            with st.spinner("Claude is generating your test cases..."):

                dataframe = generate_test_cases(
                    requirement=requirement,
                    number_of_cases=number_of_cases,
                    figma_url=figma_url.strip() or None
                )

                excel_file = create_excel_file(dataframe)

                st.session_state["test_cases"] = dataframe
                st.session_state["excel_file"] = excel_file.getvalue()

            st.success(
                f"Successfully generated {len(dataframe)} test cases!"
            )

        except Exception as error:
            st.error(f"Test case generation failed: {error}")


# --------------------------------------------------
# Results and download
# --------------------------------------------------

if "test_cases" in st.session_state:

    st.divider()
    st.subheader("4. Generated Test Cases")

    dataframe = st.session_state["test_cases"]

    st.dataframe(
        dataframe,
        use_container_width=True,
        hide_index=True
    )

    st.download_button(
        label="📥 Download Excel Test Cases",
        data=st.session_state["excel_file"],
        file_name="AI_Generated_Test_Cases.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
        use_container_width=True
    )

    st.caption(
        "Excel contains all six requested columns, "
        "formatted headers, filters and wrapped text."
    )
