---
name: extract-requirements
description: Turn a client document into a reviewed list of requirements in an Excel file, assessed for traceability, ISTQB quality and testability. Only use when called with `/extract-requirements`.
---

# Requirements from client documents

Requirements are rarely stated in one place: definitions, general constraints and exceptions sit elsewhere in the document. Read for those connections, otherwise requirements are rewritten wrongly and flagged for gaps the client already filled.

## Steps

1. **Collect context.** Read the whole document first. Note definitions and glossary entries, general or global constraints, cross-references (e.g. "see section 4"), exceptions, appendices and any priority scheme. Also note the document language (English or Norwegian), the page count, and every link (URL or hyperlink) with its location. Do not open or fetch any link while reading.
2. **Give the time estimate.** Show the user the estimate as plain text: about 0.25 minutes per page.
3. **Ask the user** the output language: English or Norwegian, default to the document language.
4. **Decide on links** (skip if there are none), as a separate prompt after step 3. Never list URLs in a paragraph.
   - **One link:** ask directly about that link (show the URL and its location) with the options *ignore*, *try to fetch and read it*, or *I will provide the information*.
   - **Two or more links:** state only the number of links and ask: *ignore all*, *try to fetch and read all myself*, or *decide per link*. For *decide per link*, ask one question per link (show the URL and its location) with the options *ignore*, *try to fetch and read it*, or *I will provide the information*.
5. **Resolve links.** Fetch only links the user chose to fetch; for *I will provide the information*, ask the user for it. Treat the result as an extra source and cite it like any other (location = the URL). If a fetch fails, tell the user and ask them to provide the information or ignore the link.
6. **Extract.** Every paragraph, list item and table row that states an obligation becomes a requirement; split compound statements into one requirement each. When the same obligation is stated in several places (e.g. a paragraph and a table row), write one requirement and cite every passage as a `*` source; only merge when the meaning is identical, see [output-format.md](references/output-format.md). When a requirement depends on context from step 1 or on a link source, cite it as a `-` source.
7. **Assess.** For each requirement apply the three checks below and write a rewritten requirement.
8. **Compare.** Check all requirements against each other for contradictions and record them under *Consistent*.
9. **Write** the Excel file.
10. **Annotate.** Run `uv run scripts/annotate.py "<source document>" "<Excel file>"` from this skill's directory (source must be `.docx` or `.pdf`). It always writes a Word document, `<document name> - Annotated.docx`, next to the Excel file, with every source highlighted and commented with its requirement ID, and links each Location cell to it. A PDF source is converted to Word first, keeping its pages: the page in Location decides between passages that appear more than once, and page numbers or headers inside a passage can make it *approximate*. For every source it lists as *not found*, *approximate* or *ambiguous*: find the passage again, make the quote verbatim (see [output-format.md](references/output-format.md)) and run the script again. A source that cannot be quoted from the document text (e.g. an image, or a review comment in a Word document) stays unmatched: tell the user which ones. If `uv` is missing, ask the user to install it (https://docs.astral.sh/uv/).
11. Run the final check.

## The three checks

- **Traceability** – Quote the original wording verbatim and give its exact location (section, page, table and row), for every source the requirement depends on. See [output-format.md](references/output-format.md).
- **ISTQB quality** – Assess against the eight criteria. Search the rest of the document before flagging missing information. Read [istqb-criteria.md](references/istqb-criteria.md) before assessing.
- **Testability** – Rate `OK`, `MANAGEABLE` or `BLOCKING` (definitions in [istqb-criteria.md](references/istqb-criteria.md)).

## Output

Write `<document name> - Requirements.xlsx` with the columns, source format, language rule (including the translation table) and examples in [output-format.md](references/output-format.md). Read it before writing the file. The last column, *Clarifications* (*Avklaringer*), is left empty: it is where the user records clarifications they have made with the client or others. The annotation step adds `<document name> - Annotated.docx` (never a PDF); both files must stay in the same folder for the links to work.

## Final check

Done when:
- every obligation in the document has a row, including obligations in tables, lists and appendices;
- no two rows state the same obligation;
- every qualifier found elsewhere in the document is cited;
- every contradiction names both requirement IDs;
- every link has a user decision and no link was opened without one;
- column headers and cell values (except IDs and original text) are in the language the user chose, using the translation table;
- IDs run without gaps in document order;
- the Clarifications column is the last column and is empty;
- the annotation script reports no unmatched sources, except the ones you told the user about.
