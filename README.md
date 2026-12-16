[README.md](https://github.com/user-attachments/files/36470088/README.md)
# Woolems Job Description Generator

A reusable Python project that produces the 15 editable Word job descriptions using the minimalist Woolems document design. It includes the revised Field Technician position (HR-JD-014), not the superseded Laborer position.

## Files

- `woolems_job_description_generator.py` – the Python program. It controls the Word formatting, page layout, styles, headings, metadata grid, headers, footers, native page-number fields and signature lines.
- `woolems_positions.json` – the content for all 15 positions. This is the file to edit when responsibilities, qualifications, reports-to relationships or other role details change.
- `requirements.txt` – Python dependency.
- `README.md` – these instructions.

## First-time setup on Mac

Unzip the package and keep all four files in the same folder. In Terminal, change to that folder (you can type `cd ` and then drag the unzipped folder into the Terminal window):

```bash
cd "/path/to/the/unzipped/folder"
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
```

The virtual environment avoids changing system Python packages. The code requires Python 3.10 or later and python-docx 1.1 or later. Use `python3` rather than `python` if your Mac does not recognize the latter command.

## Generate documents

Generate all 15:

```bash
python3 woolems_job_description_generator.py
```

The program creates a folder named `generated_job_descriptions` next to the script.

List the available positions without generating any files:

```bash
python3 woolems_job_description_generator.py --list
```

Generate only the Field Technician description, by code or role title:

```bash
python3 woolems_job_description_generator.py --role HR-JD-014
python3 woolems_job_description_generator.py --role "Field Technician"
```

Generate several positions or choose another destination:

```bash
python3 woolems_job_description_generator.py --role CFO --role HR-JD-015 --output-dir revised_drafts
```

The script will not overwrite existing descriptions by default. To intentionally regenerate the same files:

```bash
python3 woolems_job_description_generator.py --overwrite
```

Close the target document in Word before overwriting it. Alternatively, use `--output-dir` to write a new revision folder and keep the previous files.

## Using CodeRunner

Open the Python file in CodeRunner. Keep the JSON file in the same folder: the program finds it relative to the script, so it does not depend on CodeRunner's working directory.

Set CodeRunner's Python interpreter to the Python environment in which python-docx is installed (the virtual environment's `.venv/bin/python3` if you followed the instructions above). The default run generates all positions. Terminal may be simpler if you want to use optional arguments such as `--role` or `--list`.

## Revise an existing position

1. Open `woolems_positions.json` in a text editor. Save a copy before making major changes.
2. Search for the desired document code, e.g. `HR-JD-014`.
3. Edit the appropriate value, keeping JSON's double quotes, brackets, and commas intact.
4. Save the file with UTF-8 encoding.
5. Regenerate the role using `--role HR-JD-014`.

For example, the metadata portion of a role includes entries like:

```json
{"label": "REPORTS TO (PROPOSED)", "value": "Foreman / designated field supervisor"}
```

Change the value to the approved reporting arrangement once confirmed.

The top-level data also holds the company wordmark, header, author, footer status and footer date. Change these deliberately when updating document control. The metadata entry labeled DOCUMENT STATUS is position-specific and should be updated alongside the footer status when formally issuing descriptions.

## Add a new position

Copy an existing object from the `positions` array. Change its unique `document_id`, `title`, `filename`, `job_family`, six metadata entries, overview, duty groups, qualifications, work environment, performance expectations and acknowledgment as needed. Save the revised JSON.

Each duty subsection is a heading and a list of bullets:

```json
{
  "heading": "Project coordination",
  "bullets": [
    "Describe the first essential function.",
    "Describe the second essential function."
  ]
}
```

The program validates the required information, unique document IDs and filenames before generating any files. A position's `duties_page_1` and `duties_page_2` control the intended page break. If the second set is empty, no explicit page break is inserted. Keep duty groups concise to preserve layout.

## Change the design

The formatting constants near the top of the Python file control the font, colors and margins. The `configure_document()` function defines the paragraph and heading styles; the header, footer, metadata grid and signature formatting each have their own functions. Changes apply to every generated description.

## Review before issuing

The supplied data reproduces the previously prepared drafts. Reporting arrangements, qualifications, classification, physical requirements and approval limits remain subject to Woolems management and HR confirmation. The generator is not an HR classification or legal-compliance decision engine.

The default page split matches the two-page design for these 15 positions. Word may paginate differently depending on fonts, edits or printer settings. Inspect every generated file before distributing it; large additions may cause a third page. The script does not automatically shrink type, force a page count, or replace files unless explicitly instructed.

## Verification

The supplied generator was tested in the workspace: all 15 documents were generated, and their visible text, paragraph styles, tables and header/footer text were compared successfully against the preceding draft collection. Generating individual positions, selecting by title or document number, duplicate-output protection and explicit overwrite were also tested.
