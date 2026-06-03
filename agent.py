import os
import json
import pandas as pd
from dotenv import load_dotenv
from docx import Document
from openai import OpenAI

load_dotenv()

api_key = os.getenv("OPENAI_API_KEY")

if not api_key:
    raise ValueError("OPENAI_API_KEY not found in .env file")

client = OpenAI(api_key=api_key)


def read_prd_docx(file_path):
    doc = Document(file_path)
    return "\n".join([para.text for para in doc.paragraphs if para.text.strip()])


def generate_test_cases(prd_text):
    prompt = f"""
You are a Senior QA Test Analyst.

Read the PRD below and generate detailed manual test cases.

For each test case include:
- test_case_id
- title
- module
- priority
- test_type
- test_design_technique
- preconditions
- test_steps
- expected_result
- test_data
- acceptance_criteria_reference

Important rules:
- Generate test cases using recognized test design techniques.
- Use Equivalence Partitioning for valid/invalid input classes.
- Use Boundary Value Analysis for min/max/range validations.
- Use Decision Table Testing for business rule combinations.
- Use State Transition Testing where workflow/status changes exist.
- Use Error Guessing for common user mistakes and failure scenarios.
- Clearly mention which technique is used for each test case.

PRD:
{prd_text}
"""

    response = client.responses.create(
        model="gpt-4.1-mini",
        input=prompt,
        text={
            "format": {
                "type": "json_schema",
                "name": "test_case_schema",
                "schema": {
                    "type": "object",
                    "properties": {
                        "test_cases": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "test_case_id": {"type": "string"},
                                    "title": {"type": "string"},
                                    "module": {"type": "string"},
                                    "priority": {"type": "string"},
                                    "test_type": {"type": "string"},
                                    "preconditions": {"type": "string"},
                                    "test_steps": {"type": "array", "items": {"type": "string"}},
                                    "expected_result": {"type": "string"},
                                    "test_data": {"type": "string"},
                                    "acceptance_criteria_reference": {"type": "string"},
                                    "test_design_technique": {"type": "string"}
                                },
                                "required": [
                                    "test_case_id",
                                    "title",
                                    "module",
                                    "priority",
                                    "test_type",
                                    "preconditions",
                                    "test_steps",
                                    "expected_result",
                                    "test_data",
                                    "acceptance_criteria_reference",
                                    "test_design_technique"
                                ],
                                "additionalProperties": False
                            }
                        }
                    },
                    "required": ["test_cases"],
                    "additionalProperties": False
                }
            }
        }
    )

    return json.loads(response.output_text)


def export_to_excel(test_cases_json, output_file):
    rows = []

    for tc in test_cases_json["test_cases"]:
        rows.append({
            "Test Case ID": tc["test_case_id"],
            "Title": tc["title"],
            "Module": tc["module"],
            "Priority": tc["priority"],
            "Test Type": tc["test_type"],
            "Preconditions": tc["preconditions"],
            "Steps": "\n".join(tc["test_steps"]),
            "Expected Result": tc["expected_result"],
            "Test Data": tc["test_data"],
            "AC Reference": tc["acceptance_criteria_reference"],
            "Test Design Technique": tc["test_design_technique"]
        })

    df = pd.DataFrame(rows)
    df.to_excel(output_file, index=False)


if __name__ == "__main__":
    prd_file_path = "sample_prd.docx"

    print("Reading PRD...")
    prd_text = read_prd_docx(prd_file_path)

    print("Generating test cases using AI...")
    test_cases = generate_test_cases(prd_text)

    print("Saving output...")
    export_to_excel(test_cases, "generated_test_cases.xlsx")
    print("Done! Test cases saved to generated_test_cases.xlsx")