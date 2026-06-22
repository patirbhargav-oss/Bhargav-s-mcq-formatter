import streamlit as st
import re
from io import BytesIO
from docx import Document
from docx.shared import Inches

st.set_page_config(page_title="MCQ Formatter", layout="wide")

st.title("📚 Bhargav's MCQ Formatter")

raw_text = st.text_area(
    "Paste Questions Here",
    height=400
)

if st.button("Format MCQs"):

    blocks = re.split(r'\n(?=Q\d+\.)', raw_text.strip())

    doc = Document()

    answer_map = {
        "A": "1",
        "B": "2",
        "C": "3",
        "D": "4"
    }

    total_questions = 0

    for block in blocks:

        if not block.strip():
            continue

        lines = [x.strip() for x in block.split("\n") if x.strip()]

        question_lines = []
        options = []
        solution_lines = []
        answer = ""

        after_options = False

        for line in lines:

            # Answer
            if line.lower().startswith("answer"):
                answer = line.split(":", 1)[-1].strip().upper()

            # Option lines
            elif re.match(r'^[A-D][\.\)]', line):
                option_text = re.sub(r'^[A-D][\.\)]\s*', '', line)
                options.append(option_text)
                after_options = True

            # Everything after options becomes solution
            elif after_options:
                solution_lines.append(line)

            # Question part
            else:
                question_lines.append(line)

        # Join question
        question = "\n".join(question_lines)

        # Remove Q1.
        question = re.sub(r'^Q\d+\.\s*', '', question)

        # Remove bracket part
        question = re.sub(r'^\([^)]*\)\s*', '', question)

        solution = "\n".join(solution_lines)

        # Remove "Answer: A" from solution if present
        solution = re.sub(
            r'Answer\s*:\s*[A-D]',
            '',
            solution,
            flags=re.IGNORECASE
        ).strip()

        answer_numeric = answer_map.get(answer, answer)

        # Create table
        table = doc.add_table(rows=0, cols=2)
        table.style = "Table Grid"

        # Narrow left column
        table.columns[0].width = Inches(1.3)

        # Wide right column
        table.columns[1].width = Inches(5.8)

        # Helper function
        def add_row(label, value):
            row = table.add_row().cells
            row[0].text = label
            row[1].text = value

            row[0].width = Inches(1.3)
            row[1].width = Inches(5.8)

        # Question
        add_row("Question", question)

        # Type
        add_row("Type", "multiple_choice")

        # Options
        for option in options:
            add_row("Option", option)

        # Answer
        add_row("Answer", answer_numeric)

        # Solution
        add_row("Solution", solution)

        # Positive marks
        add_row("Positive Marks", "2")

        # Negative marks
        add_row("Negative Marks", "0.5")

        doc.add_paragraph()

        total_questions += 1

    buffer = BytesIO()
    doc.save(buffer)

    st.success(f"{total_questions} questions detected.")

    st.download_button(
        "📥 Download Word",
        data=buffer.getvalue(),
        file_name="formatted_mcqs.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
