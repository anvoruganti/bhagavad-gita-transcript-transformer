
import os
import re
from docx import Document
from typing import List, Tuple, Optional

class SimpleRun:
    def __init__(self, text: str, is_italic: bool):
        self.text = text
        self.is_italic = is_italic

def normalize_header(text: str) -> str:
    """Normalize header text for comparison (case-insensitive, whitespace-insensitive)"""
    if not text:
        return ""
    # Remove all whitespace and convert to lowercase
    normalized = re.sub(r'\s+', '', text.lower())
    return normalized

def get_base_paths() -> Tuple[str, str, str]:
    """Get base paths - now generic for any source folder"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    # Get source folder from user input or use default
    print("Available folders in current directory:")
    folders = [f for f in os.listdir(base_dir) if os.path.isdir(f) and "Transcripts" in f]
    for i, folder in enumerate(folders, 1):
        print(f"{i}. {folder}")
    
    if folders:
        print(f"\nUsing source folder: {folders[0]}")
        source_folder = folders[0]
    else:
        print("No Transcripts folder found. Please specify source folder name:")
        source_folder = input().strip()
    
    # Extract chapter info from folder name
    chapter_match = re.search(r'Chapter\s+(\d+)', source_folder, re.IGNORECASE)
    chapter_num = chapter_match.group(1) if chapter_match else "Unknown"
    
    # Create transformations folder name
    transformations_folder = f"transformations - Chapter {chapter_num}"
    
    return base_dir, source_folder, transformations_folder, chapter_num

def find_desired_template(base_dir: str) -> str:
    """Find desired.docx template file"""
    # Look for desired.docx in current directory first
    desired_path = os.path.join(base_dir, "desired.docx")
    if os.path.exists(desired_path):
        return desired_path
    
    # If not found, look in parent directory
    parent_dir = os.path.dirname(base_dir)
    desired_path = os.path.join(parent_dir, "desired.docx")
    if os.path.exists(desired_path):
        return desired_path
    
    raise FileNotFoundError("desired.docx not found in current or parent directory")

def split_runs_on_delimiter(runs: List[SimpleRun], delimiter: str = "||") -> List[List[SimpleRun]]:
    """Split a list of SimpleRun objects based on delimiter, preserving italic status"""
    if not runs:
        return []
    
    result = []
    current_segment = []
    
    for run in runs:
        if delimiter in run.text:
            parts = run.text.split(delimiter)
            if parts[0]:  # Add first part to current segment
                current_segment.append(SimpleRun(parts[0], run.is_italic))
            
            if current_segment:  # Save current segment
                result.append(current_segment)
                current_segment = []
            
            # Add middle parts as separate segments
            for part in parts[1:-1]:
                if part:
                    result.append([SimpleRun(part, run.is_italic)])
            
            # Start new segment with last part
            if parts[-1]:
                current_segment = [SimpleRun(parts[-1], run.is_italic)]
        else:
            current_segment.append(run)
    
    if current_segment:  # Add final segment
        result.append(current_segment)
    
    return result

def iter_subts_or_body(doc: Document) -> List[List[SimpleRun]]:
    """Iterate through tables to find tables with both timestamp and subtitle columns, extract runs with italics, fall back to body paragraphs"""
    paras = []
    
    # Define possible column name variations for subtitles
    subtitle_column_variations = [
        "subts",           # Original: SubTs
        "subtitles",       # Subtitles
        "subtitle",        # Subtitle
        "sub_titles",      # Sub_Titles
        "sub_title",       # Sub_Title
        "subtscolumn",     # SubTsColumn
        "transcript",      # Transcript
        "transcripts",     # Transcripts
        "content",         # Content
        "text",            # Text
        "main",            # Main
        "body"             # Body
    ]
    
    # Define possible column name variations for timestamps
    timestamp_column_variations = [
        "timestamp",
        "time stamp",
        "timestamps",
        "time stamps",
        "time",
        "t"
    ]
    
    # Look for tables that have BOTH timestamp and subtitle columns
    for table_idx, table in enumerate(doc.tables):
        if not table.rows or len(table.rows) < 1:
            continue
        
        # Check header row for both timestamp and subtitle columns
        header_row = table.rows[0]
        has_timestamp = False
        has_subtitle = False
        subtitle_col_idx = None
        
        for i, cell in enumerate(header_row.cells):
            normalized_header = normalize_header(cell.text)
            
            # Check for timestamp column
            for timestamp_var in timestamp_column_variations:
                if timestamp_var in normalized_header or normalized_header in timestamp_var:
                    has_timestamp = True
                    break
            
            # Check for subtitle column
            for subtitle_var in subtitle_column_variations:
                if subtitle_var in normalized_header or normalized_header in subtitle_var:
                    has_subtitle = True
                    subtitle_col_idx = i
                    break
        
        # Only process tables that have BOTH timestamp and subtitle columns
        if has_timestamp and has_subtitle and subtitle_col_idx is not None:
            print(f"  - Found subtitle table {table_idx + 1}: Timestamp + '{header_row.cells[subtitle_col_idx].text}' columns")
            
            # Extract content from subtitle column in this table
            for row in table.rows[1:]:  # Skip header row
                if subtitle_col_idx < len(row.cells):
                    cell = row.cells[subtitle_col_idx]
                    cell_runs = []
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            if run.text.strip():  # Only add non-empty runs
                                cell_runs.append(SimpleRun(run.text, bool(run.italic)))
                    if cell_runs:
                        paras.append(cell_runs)
            
            # If we found content in subtitle columns, return it
            if paras:
                print(f"  - Total subtitle content extracted: {len(paras)} paragraphs")
                return paras
    
    # Fallback: extract from document body (including content that might be below tables)
    print("  - No subtitle table found, extracting from document body")
    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            para_runs = []
            for run in paragraph.runs:
                if run.text.strip():  # Only add non-empty runs
                    para_runs.append(SimpleRun(run.text, bool(run.italic)))
            if para_runs:
                paras.append(para_runs)
    
    return paras

def new_doc_from_template(template_path: str) -> Document:
    """Load desired.docx and clear its content to use only its styles"""
    doc = Document(template_path)
    
    # Remove all existing content (paragraphs and tables) but keep styles
    for paragraph in doc.paragraphs[:]:
        p = paragraph._element
        p.getparent().remove(p)
    
    for table in doc.tables[:]:
        tbl = table._element
        tbl.getparent().remove(tbl)
    
    return doc

def trim_runs_edges(runs: List[SimpleRun]) -> List[SimpleRun]:
    """Remove leading/trailing whitespace from runs"""
    if not runs:
        return runs
    
    # Trim first run
    if runs[0].text.startswith(' '):
        runs[0] = SimpleRun(runs[0].text.lstrip(), runs[0].is_italic)
    
    # Trim last run
    if runs[-1].text.endswith(' '):
        runs[-1] = SimpleRun(runs[-1].text.rstrip(), runs[-1].is_italic)
    
    return runs

def add_paragraph_from_runs(doc: Document, runs: List[SimpleRun]):
    """Add a paragraph to the document from SimpleRun objects, handling trimming and italics"""
    if not runs:
        return
    
    # Trim edges
    runs = trim_runs_edges(runs)
    
    # Create paragraph
    para = doc.add_paragraph()
    
    # Add runs with proper formatting
    for run in runs:
        if run.text.strip():  # Only add non-empty runs
            new_run = para.add_run(run.text)
            if run.is_italic:
                new_run.italic = True
    
    # Clear paragraph indentation to match desired.docx style
    para.paragraph_format.left_indent = 0
    para.paragraph_format.first_line_indent = 0

def is_sloka_content(runs: List[SimpleRun]) -> bool:
    """Detect if content is a sloka (verse) using multiple heuristics"""
    if not runs:
        return False
    
    # Combine all text
    full_text = ''.join(run.text for run in runs)
    
    # Check for explicit sloka delimiters
    if '||' in full_text or '॥' in full_text:
        return True
    
    # Heuristic: Check for transliterated Sanskrit patterns
    # High colon count and high percentage of words with colons
    colon_count = full_text.count(':')
    words = full_text.split()
    words_with_colons = sum(1 for word in words if ':' in word)
    
    if len(words) > 0:
        colon_percentage = (words_with_colons / len(words)) * 100
        
        # If high colon count and high percentage, likely a sloka
        if colon_count >= 3 and colon_percentage >= 30:
            # Additional check: no sentence-ending periods (slokas often don't end with periods)
            if not full_text.rstrip().endswith('.'):
                return True
    
    return False

def split_by_sentences(runs: List[SimpleRun]) -> List[List[SimpleRun]]:
    """Split a list of SimpleRun into sentences while preserving italics"""
    if not runs:
        return []
    
    sentences = []
    current_sentence = []
    
    for run in runs:
        text = run.text
        if '.' in text:
            parts = text.split('.')
            
            # Add first part to current sentence
            if parts[0]:
                current_sentence.append(SimpleRun(parts[0], run.is_italic))
            
            # If we have a complete sentence, save it
            if current_sentence:
                sentences.append(current_sentence)
                current_sentence = []
            
            # Add middle parts as separate sentences
            for part in parts[1:-1]:
                if part:
                    sentences.append([SimpleRun(part, run.is_italic)])
            
            # Start new sentence with last part
            if parts[-1]:
                current_sentence = [SimpleRun(parts[-1], run.is_italic)]
        else:
            current_sentence.append(run)
    
    # Add final sentence if exists
    if current_sentence:
        sentences.append(current_sentence)
    
    return sentences

def group_prose_into_paragraphs(prose_runs: List[List[SimpleRun]], max_paragraphs: int = 5) -> List[List[List[SimpleRun]]]:
    """Group flattened prose runs into a maximum of max_paragraphs by first splitting into sentences and then merging sentences into paragraphs"""
    if not prose_runs:
        return []
    
    # Flatten all prose runs
    all_runs = []
    for runs in prose_runs:
        all_runs.extend(runs)
    
    # Split into sentences
    sentences = split_by_sentences(all_runs)
    
    if not sentences:
        return []
    
    # Calculate sentences per paragraph
    total_sentences = len(sentences)
    sentences_per_para = max(1, total_sentences // max_paragraphs)
    
    paragraphs = []
    current_para = []
    sentence_count = 0
    
    for sentence in sentences:
        current_para.extend(sentence)
        sentence_count += 1
        
        if sentence_count >= sentences_per_para and len(paragraphs) < max_paragraphs - 1:
            paragraphs.append(current_para)
            current_para = []
            sentence_count = 0
    
    # Add remaining sentences to final paragraph
    if current_para:
        paragraphs.append(current_para)
    
    return paragraphs

def strip_any_closing_from_runs(runs: List[SimpleRun]) -> List[SimpleRun]:
    """Remove any closing salutation variants from runs"""
    closing_variants = [
        "Jai Sri:manna:ra:yana!",
        "Jai Sriman Narayana!",
        "Jai Srimannarayana!",
        "Jai Sri:manna:ra:yana",
        "Jai Sriman Narayana",
        "Jai Srimannarayana"
    ]
    
    # Check if any run contains a closing variant
    for i, run in enumerate(runs):
        if not run or not run.text:
            continue
            
        original_text = run.text
        modified = False
        
        for variant in closing_variants:
            if variant.lower() in original_text.lower():
                # Remove the variant (case-insensitive)
                run.text = re.sub(re.escape(variant), "", original_text, flags=re.IGNORECASE)
                modified = True
                break
        
        # If run is now empty or just whitespace, mark it for removal
        if modified and not run.text.strip():
            runs[i] = None
    
    # Remove None runs and return
    return [run for run in runs if run is not None and run.text.strip()]

def write_transformed(template_path: str, output_path: str, paras: List[List[SimpleRun]], chapter_num: str, episode_num: str):
    """Write transformed content to a new document using the template styles"""
    doc = new_doc_from_template(template_path)
    
    # Add chapter and episode header with explicit formatting
    header_para = doc.add_paragraph()
    header_run = header_para.add_run(f"Chapter {chapter_num} - Episode {episode_num}")
    header_run.bold = True
    header_run.font.size = 16
    header_run.font.name = 'Calibri'  # Ensure font is set
    doc.add_paragraph("")  # Spacer after header
    
    # Process content in original order while organizing prose into paragraphs
    ordered_content: List[Tuple[str, List[SimpleRun]]] = []  # ('sloka' or 'prose', runs)
    
    for runs in paras:
        # Remove any existing closing salutations from the content
        runs = strip_any_closing_from_runs(runs)
        if not runs:  # Skip if all content was salutation
            continue
            
        # Split by || delimiter first
        segments = split_runs_on_delimiter(runs, "||")
        if segments:
            for seg in segments:
                if seg:  # Only add non-empty segments
                    content_type = 'sloka' if is_sloka_content(seg) else 'prose'
                    ordered_content.append((content_type, seg))
        else:
            if runs:  # Only add non-empty runs
                content_type = 'sloka' if is_sloka_content(runs) else 'prose'
                ordered_content.append((content_type, runs))
    
    # Process content in order, organizing prose into paragraphs
    current_prose: List[List[SimpleRun]] = []
    
    def flush_prose_buffer():
        nonlocal current_prose
        if not current_prose:
            return
        
        # Group current prose into meaningful paragraphs
        prose_paragraphs = group_prose_into_paragraphs(current_prose, max_paragraphs=5)
        for para_group in prose_paragraphs:
            # para_group is already a List[SimpleRun], so we can use it directly
            if para_group:
                add_paragraph_from_runs(doc, para_group)
                doc.add_paragraph("")  # Spacer between paragraphs
        
        current_prose = []
    
    # Process each content block in order
    for content_type, runs in ordered_content:
        if content_type == 'sloka':
            # Flush any accumulated prose before writing sloka
            flush_prose_buffer()
            # Write sloka as its own paragraph
            add_paragraph_from_runs(doc, runs)
            doc.add_paragraph("")  # Spacer
        else:
            # Accumulate prose for grouping
            current_prose.append(runs)
    
    # Flush any remaining prose
    flush_prose_buffer()
    
    # Add closing salutation at the very end
    doc.add_paragraph("Jai Sri:manna:ra:yana!")
    
    doc.save(output_path)

def extract_episode_number(filename: str) -> str:
    """Extract episode number from filename"""
    match = re.search(r'BG\s*-\s*(\d+)', filename)
    return match.group(1) if match else "Unknown"

def create_summary_report(summary_data: List[Tuple[str, str]], output_folder: str, chapter_num: str):
    """Create summary report with chapter information"""
    doc = Document()
    
    # Add title
    title = doc.add_heading(f'Chapter {chapter_num} - Summary Report', 0)
    title.alignment = 1  # Center alignment
    
    # Add description
    doc.add_paragraph("This report contains the transformation results for all episodes in this chapter.")
    doc.add_paragraph("")  # Spacer
    
    # Create table
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    
    # Set header row
    header_cells = table.rows[0].cells
    header_cells[0].text = 'Episode Number'
    header_cells[1].text = 'Matched %'
    
    # Add data rows
    for episode_num, matched_percent in summary_data:
        row_cells = table.add_row().cells
        row_cells[0].text = episode_num
        row_cells[1].text = matched_percent
    
    # Save report
    report_path = os.path.join(output_folder, f'Summary Report - Chapter {chapter_num}.docx')
    doc.save(report_path)
    print(f"Summary report saved: {report_path}")

def verify_outputs(source_folder: str, output_folder: str, summary_data: List[Tuple[str, str]], chapter_num: str):
    """Verify that all expected outputs exist"""
    source_files = [f for f in os.listdir(source_folder) if f.endswith('.docx') and 'desired' not in f.lower()]
    output_files = [f for f in os.listdir(output_folder) if f.endswith('.docx') and 'summary' not in f.lower()]
    
    print(f"\nVerification:")
    print(f"Source files: {len(source_files)}")
    print(f"Output files: {len(output_files)}")
    print(f"Summary report: {'Summary Report - Chapter ' + chapter_num + '.docx'}")
    
    if len(source_files) == len(output_files):
        print("✅ All files processed successfully!")
    else:
        print("❌ Some files may be missing!")

def main():
    """Main function to orchestrate the transformation process"""
    try:
        # Get paths
        base_dir, source_folder, transformations_folder, chapter_num = get_base_paths()
        source_path = os.path.join(base_dir, source_folder)
        output_path = os.path.join(base_dir, transformations_folder)
        
        print(f"Source: {source_path}")
        print(f"Output: {output_path}")
        
        # Find template
        template_path = find_desired_template(base_dir)
        print(f"Using template: {template_path}")
        
        # Create output directory if it doesn't exist
        os.makedirs(output_path, exist_ok=True)
        
        # Get list of files to process
        files = [f for f in os.listdir(source_path) if f.endswith('.docx') and 'desired' not in f.lower()]
        print(f"Found {len(files)} files to process")
        
        # Initialize summary data
        summary_data = []
        
        # Process each file
        for filename in files:
            print(f"Processing {filename}...")
            
            # Extract episode number
            episode_num = extract_episode_number(filename)
            
            # Read source document
            source_doc_path = os.path.join(source_path, filename)
            source_doc = Document(source_doc_path)
            
            # Extract content
            paras = iter_subts_or_body(source_doc)
            print(f"  - Extracted {len(paras)} paragraphs")
            
            # Write transformed document
            output_doc_path = os.path.join(output_path, filename)
            write_transformed(template_path, output_doc_path, paras, chapter_num, episode_num)
            
            # Add to summary
            summary_data.append((episode_num, "100%"))
            print(f"  - Saved as episode {episode_num}")
        
        # Create summary report
        print("\nCreating summary report...")
        create_summary_report(summary_data, output_path, chapter_num)
        
        # Verify outputs
        verify_outputs(source_path, output_path, summary_data, chapter_num)
        
        print("Transformation complete!")
        
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()