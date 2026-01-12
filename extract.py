#!/usr/bin/env python3
"""
Extract track changes and comments from DOCX files.

This script extracts all track changes (insertions, deletions) and comments
from a DOCX file, displaying them in the terminal and saving to an output DOCX file.

All processing is done locally - no external API calls or cloud services.
"""

import sys
import json
from dataclasses import dataclass, asdict
from datetime import datetime
from pathlib import Path
from typing import Any, Optional
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import RGBColor
from lxml import etree


@dataclass
class TrackChange:
    """Represents a tracked change in a document."""

    author: str
    date: str
    change_type: str  # "insertion" or "deletion"
    content: str
    container_id: str = "unknown"  # Logical container (table cell, para, etc.)


@dataclass
class Comment:
    """Represents a comment in a document."""

    author: str
    date: str
    text: str
    referenced_text: str


def extract_text_from_element(element: Any, include_deleted: bool = False) -> str:
    """Extract all text content from an XML element.
    
    Args:
        element: XML element to extract text from
        include_deleted: If True, also extract text from w:delText elements (for deletions)
    """
    text_parts = []
    
    # Extract regular text
    for text_node in element.xpath(".//w:t", namespaces=element.nsmap):
        if text_node.text:
            text_parts.append(text_node.text)
    
    # Extract deleted text if requested (deletions use w:delText instead of w:t)
    if include_deleted:
        for text_node in element.xpath(".//w:delText", namespaces=element.nsmap):
            if text_node.text:
                text_parts.append(text_node.text)
    
    return "".join(text_parts)


def get_logical_container_id(element: Any) -> str:
    """
    Find the logical container for a change and return a unique position-based ID.
    Handles tables, lists, paragraphs, and other document structures.
    Priority order: Table Cell > Paragraph > Fallback
    """
    parent = element
    table_cell_id = None
    paragraph_id = None
    
    # Traverse UP to find containers
    while parent is not None:
        tag = parent.tag
        
        # Check for Table Cell
        if tag == qn("w:tc") and table_cell_id is None:
            # Get row and cell indices
            row = parent.getparent()
            if row is not None and row.tag == qn("w:tr"):
                table = row.getparent()
                if table is not None and table.tag == qn("w:tbl"):
                    # Find row index
                    all_rows = table.xpath(".//w:tr", namespaces=parent.nsmap)
                    row_idx = all_rows.index(row) if row in all_rows else 0
                    # Find cell index
                    all_cells = row.xpath(".//w:tc", namespaces=parent.nsmap)
                    cell_idx = all_cells.index(parent) if parent in all_cells else 0
                    table_cell_id = f"table_r{row_idx}_c{cell_idx}"
        
        # Check for Paragraph (store it, but keep looking for table cell)
        elif tag == qn("w:p") and paragraph_id is None and table_cell_id is None:
            # Find the root body element
            body = parent
            while body is not None and body.tag != qn("w:body") and body.tag != qn("w:tc"):
                body = body.getparent()
            
            if body is not None:
                # Count all preceding paragraphs in the container
                all_paras = body.xpath(".//w:p", namespaces=parent.nsmap)
                para_idx = all_paras.index(parent) if parent in all_paras else 0
                paragraph_id = f"para{para_idx}"
            
        parent = parent.getparent()
    
    # Priority: Return Table Cell ID if found, otherwise Paragraph ID
    if table_cell_id:
        return table_cell_id
    if paragraph_id:
        return paragraph_id
    
    # Fallback to element-based ID
    return f"unknown_{id(element)}"


def extract_track_changes(docx_path: Path) -> list[TrackChange]:
    """
    Extract all track changes from a DOCX file by parsing the underlying XML.
    Groups consecutive changes in the same table cell or paragraph.

    Args:
        docx_path: Path to the DOCX file

    Returns:
        List of TrackChange objects
    """
    track_changes = []
    
    # Keep track of changes to merge consecutive ones in same context
    change_groups: dict[tuple[str, str, str, str], list[str]] = {}

    # DOCX files are ZIP archives containing XML files
    with ZipFile(docx_path, "r") as docx_zip, docx_zip.open("word/document.xml") as doc_xml:
        tree = etree.parse(doc_xml)
        root = tree.getroot()

        # Define namespaces
        nsmap = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        # Collect all track changes (insertions and deletions) in document order
        all_changes = []
        
        # Find all insertions (w:ins)
        for ins in root.xpath("//w:ins", namespaces=nsmap):
            author = ins.get(qn("w:author"), "Unknown")
            date_str = ins.get(qn("w:date"), "")
            content = extract_text_from_element(ins)
            parent_id = get_logical_container_id(ins)
            
            if content.strip():
                all_changes.append({
                    "type": "insertion",
                    "author": author,
                    "date": date_str,
                    "content": content.strip(),
                    "parent_id": parent_id,
                    "element": ins,
                })

        # Find all deletions (w:del)
        for dels in root.xpath("//w:del", namespaces=nsmap):
            author = dels.get(qn("w:author"), "Unknown")
            date_str = dels.get(qn("w:date"), "")
            content = extract_text_from_element(dels, include_deleted=True)
            parent_id = get_logical_container_id(dels)

            if content.strip():
                all_changes.append({
                    "type": "deletion",
                    "author": author,
                    "date": date_str,
                    "content": content.strip(),
                    "parent_id": parent_id,
                    "element": dels,
                })


        # FILTER: Remove redundant changes (Formatting changes)
        # Identify redundant keys: same content + same container + exists as both insertion and deletion
        ins_keys = {(c["content"], c["parent_id"]) for c in all_changes if c["type"] == "insertion"}
        del_keys = {(c["content"], c["parent_id"]) for c in all_changes if c["type"] == "deletion"}
        redundant_keys = ins_keys.intersection(del_keys)
        
        if redundant_keys:
            # print(f"DEBUG: Filtering {len(redundant_keys)} redundant formatting changes")
            all_changes = [
                c for c in all_changes 
                if (c["content"], c["parent_id"]) not in redundant_keys
            ]

        # Group changes by logical container (table cell, paragraph, etc.)
        # Uses position-based IDs so changes in same location are grouped
        groups = {}
        
        for change in all_changes:
            # Group key: change_type + position-based container ID
            group_key = (
                change["type"],
                change["parent_id"],  # Position-based: table_r0_c1, para5, etc.
            )
            
            if group_key not in groups:
                groups[group_key] = []
            groups[group_key].append(change["content"])
        
        # Convert groups to TrackChange objects
        # Use the first change's metadata for author/date
        for (change_type, container_id), contents in groups.items():
            # Find the first change with this group_key to get author/date
            first_change = next(
                c for c in all_changes 
                if c["type"] == change_type and c["parent_id"] == container_id
            )
            
            track_changes.append(
                TrackChange(
                    author=first_change["author"],
                    date=format_date(first_change["date"]),
                    change_type=change_type,
                    content=" ".join(contents),
                    container_id=container_id,
                )
            )

    return track_changes



def format_date(date_str: str) -> str:
    """Format ISO date string to readable format."""
    if not date_str:
        return "Unknown"

    try:
        # Parse ISO format date
        dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    except (ValueError, AttributeError):
        return date_str


def extract_comments(docx_path: Path) -> list[Comment]:
    """
    Extract all comments from a DOCX file using direct XML parsing.
    
    Args:
        docx_path: Path to the DOCX file

    Returns:
        List of Comment objects
    """
    comments_list = []
    
    # We still need python-docx for finding references in the document body
    try:
        document = Document(str(docx_path))
    except Exception:
        # If python-docx fails to load, we can't find references
        document = None

    try:
        with ZipFile(docx_path, "r") as docx_zip:
            if "word/comments.xml" not in docx_zip.namelist():
                return []
                
            with docx_zip.open("word/comments.xml") as comments_xml:
                tree = etree.parse(comments_xml)
                root = tree.getroot()
                
                nsmap = {
                    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                }
                
                for comment_elem in root.xpath("//w:comment", namespaces=nsmap):
                    author = comment_elem.get(qn("w:author"), "Unknown")
                    date_str = comment_elem.get(qn("w:date"), "")
                    comment_text = extract_text_from_element(comment_elem)
                    
                    # Try to find the referenced text
                    comment_id = comment_elem.get(qn("w:id"))
                    referenced_text = "N/A"
                    if document and comment_id:
                        referenced_text = find_comment_reference(document, comment_id)
                    
                    if comment_text.strip():
                        comments_list.append(
                            Comment(
                                author=author,
                                date=format_date(date_str),
                                text=comment_text.strip(),
                                referenced_text=referenced_text,
                            )
                        )
                        
    except Exception as e:
        print(f"Warning: Error extracting comments: {e}")
        
    return comments_list


def find_comment_reference(document: Document, comment_id: str | None) -> str:
    """Find the text that a comment references."""
    if not comment_id:
        return "N/A"

    try:
        # Search through all paragraphs for comment reference
        for paragraph in document.paragraphs:
            for run in paragraph.runs:
                # Check if this run has a comment reference
                comment_ref = run._element.xpath(  # type: ignore[attr-defined]
                    f'.//w:commentReference[@w:id="{comment_id}"]',
                    namespaces={
                        "w": (
                            "http://schemas.openxmlformats.org/"
                            "wordprocessingml/2006/main"
                        )
                    },
                )
                if comment_ref:
                    # Return the paragraph text
                    return paragraph.text if paragraph.text.strip() else "N/A"
    except (AttributeError, TypeError):
        pass

    return "N/A"


def print_terminal_output(
    track_changes: list[TrackChange], comments: list[Comment], filename: str
) -> None:
    """Print formatted output to terminal."""
    print("\n" + "=" * 80)
    print("TRACK CHANGES AND COMMENTS EXTRACTION".center(80))
    print(f"File: {filename}".center(80))
    print("=" * 80)

    # Print Track Changes
    print("\n" + "-" * 80)
    print(f"TRACK CHANGES ({len(track_changes)} found)")
    print("-" * 80)

    if track_changes:
        for i, change in enumerate(track_changes, 1):
            print(f"\n[{i}] Type: {change.change_type.upper()}")
            print(f"    Author: {change.author}")
            print(f"    Date: {change.date}")
            print(
                f"    Content: {change.content[:200]}{'...' if len(change.content) > 200 else ''}"
            )
    else:
        print("\nNo track changes found in this document.")

    # Print Comments
    print("\n" + "-" * 80)
    print(f"COMMENTS ({len(comments)} found)")
    print("-" * 80)

    if comments:
        for i, comment in enumerate(comments, 1):
            print(f"\n[{i}] Author: {comment.author}")
            print(f"    Date: {comment.date}")
            print(f"    Comment: {comment.text[:200]}{'...' if len(comment.text) > 200 else ''}")
            print(
                f"    Ref Text: {comment.referenced_text[:100]}{'...' if len(comment.referenced_text) > 100 else ''}"
            )
    else:
        print("\nNo comments found in this document.")

    # Summary
    print("\n" + "=" * 80)
    print(f"SUMMARY: {len(track_changes)} track changes, {len(comments)} comments")
    print("=" * 80 + "\n")


def create_docx_output(
    track_changes: list[TrackChange], comments: list[Comment], output_path: Path
) -> None:
    """Create a DOCX file with extracted track changes and comments."""
    doc = Document()

    # Add title
    title = doc.add_heading("Extracted Track Changes and Comments", level=1)
    title_run = title.runs[0]
    title_run.font.color.rgb = RGBColor(0, 51, 102)

    # Add Track Changes Section
    doc.add_heading("Track Changes", level=2)

    if track_changes:
        # Create table for track changes
        table = doc.add_table(rows=1, cols=4)
        table.style = "Light Grid Accent 1"

        # Header row
        hdr_cells = table.rows[0].cells
        headers = ["#", "Type", "Author & Date", "Content"]
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            for paragraph in hdr_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True

        # Add data rows
        for i, change in enumerate(track_changes, 1):
            row_cells = table.add_row().cells
            row_cells[0].text = str(i)
            row_cells[1].text = change.change_type.capitalize()
            row_cells[2].text = f"{change.author}\n{change.date}"
            row_cells[3].text = change.content
    else:
        doc.add_paragraph("No track changes found in the document.")

    # Add Comments Section
    doc.add_paragraph()  # Spacing
    doc.add_heading("Comments", level=2)

    if comments:
        # Create table for comments
        table = doc.add_table(rows=1, cols=4)
        table.style = "Light Grid Accent 1"

        # Header row
        hdr_cells = table.rows[0].cells
        headers = ["#", "Author & Date", "Comment", "Referenced Text"]
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            for paragraph in hdr_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True

        # Add data rows
        for i, comment in enumerate(comments, 1):
            row_cells = table.add_row().cells
            row_cells[0].text = str(i)
            row_cells[1].text = f"{comment.author}\n{comment.date}"
            row_cells[2].text = comment.text
            row_cells[3].text = comment.referenced_text
    else:
        doc.add_paragraph("No comments found in the document.")

    # Save the document
    doc.save(str(output_path))



def save_to_json(
    track_changes: list[TrackChange], comments: list[Comment], output_path: Path
) -> None:
    """Save extracted data to a JSON file."""
    data = {
        "summary": {
            "track_changes_count": len(track_changes),
            "comments_count": len(comments),
        },
        "track_changes": [asdict(tc) for tc in track_changes],
        "comments": [asdict(c) for c in comments],
    }

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def main() -> None:
    """Main entry point for the extraction tool."""
    # Check command line arguments
    if len(sys.argv) != 2:
        print("Usage: uv run extract.py <path_to_docx_file>")
        print("Example: uv run extract.py document.docx")
        sys.exit(1)

    # Get input file path
    input_path = Path(sys.argv[1])

    # Validate input file
    if not input_path.exists():
        print(f"Error: File '{input_path}' not found.")
        sys.exit(1)

    if not input_path.is_file():
        print(f"Error: '{input_path}' is not a file.")
        sys.exit(1)

    if input_path.suffix.lower() != ".docx":
        print(f"Error: '{input_path}' is not a DOCX file.")
        sys.exit(1)

    try:
        print(f"\nProcessing: {input_path}")
        print("Extracting track changes and comments...")

        # Extract data
        track_changes = extract_track_changes(input_path)
        comments = extract_comments(input_path)

        # Print to terminal
        print_terminal_output(track_changes, comments, input_path.name)

        # Create output DOCX
        output_path = Path("output_extracted_changes.docx")
        create_docx_output(track_changes, comments, output_path)

        print(f"✓ Output saved to: {output_path.absolute()}")

        # Create output JSON for further processing
        json_output_path = Path("output_extracted_changes.json")
        save_to_json(track_changes, comments, json_output_path)
        print(f"✓ JSON saved to: {json_output_path.absolute()}")

    except Exception as e:
        print(f"\nError processing document: {e}")
        import traceback

        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
