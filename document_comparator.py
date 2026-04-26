import os
import re
import html
import webbrowser
from datetime import datetime
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import difflib
from docx.oxml import parse_xml
from docx.oxml.ns import qn

# Configuration
OLD_FOLDER = r'd:\Sharan_74254\2026\04_Apr\26\Compare\OLD'
NEW_FOLDER = r'd:\Sharan_74254\2026\04_Apr\26\Compare\NEW'
COMPARE_FOLDER = r'd:\Sharan_74254\2026\04_Apr\26\Compare\compare'
REPORT_FOLDER = r'd:\Sharan_74254\2026\04_Apr\26\Compare\compare'

# Create folders if they don't exist
Path(COMPARE_FOLDER).mkdir(parents=True, exist_ok=True)
Path(REPORT_FOLDER).mkdir(parents=True, exist_ok=True)

def extract_base_filename(filename):
    """Extract base filename by removing '_tud' and other suffixes"""
    name_without_ext = filename.rsplit('.', 1)[0]
    base_name = name_without_ext.replace('_tud', '')
    return base_name

def get_file_size_kb(filepath):
    """Get file size in KB"""
    if os.path.exists(filepath):
        size_bytes = os.path.getsize(filepath)
        return round(size_bytes / 1024, 1)
    return 0

def is_coversheet_content(text):
    """Check if the text is part of coversheet metadata"""
    if not text or not text.strip():
        return False
    
    coversheet_patterns = [
        r'^JID:', r'^AID:', r'^ITEM-TITLE:', r'^RECEIVED-DATE:', r'^REVISED-DATE:',
        r'^ACCEPT-DATE:', r'^COPYRIGHT-TEXT:', r'^COPYRIGHT-TYPE:', r'^COPYRIGHT-YEAR:',
        r'^COPYRIGHT-STATUS:', r'^NO-E-COMPONENTS:', r'^NO-COLOUR-FIGS:', r'^NO-WEB-COLOUR-FIGS:',
        r'^NO-BW-FIGS:', r'^NO-PHYS-FIGS:', r'^PIT:', r'^DOI:', r'^PII:', r'^ISSN-NO:',
        r'^ArticleNumber:', r'^DOCHEAD:', r'^DOCHEAD1:', r'^MARKERS:', r'^REFSTYLE:',
        r'^REFERS-TO-DOCUMENT1:', r'^REFERS-TO-PII:', r'^REFERS-TO-DOI:', r'^DOCTOPIC:',
        r'^CORR-AUTHOR:', r'^ORGANIZATION:', r'^ADDRESS:', r'^ZIPCODE:', r'^CITY:',
        r'^COUNTRY:', r'^E-MAIL:', r'^EO-ITEM-NR:', r'^JSON FILE:', r'^COPYEDIT LEVEL:',
        r'^AFFILIATION TYPE', r'^SMART-AFF RESPONSE', r'^REFERENCE STYLE', r'^CPO RESPONSE',
        r'^CUSTOMER:', r'^CONVERSION:', r'elsjour', r'Line_SEF', r'Line_manuscript',
        r'#.*?anchor', r'fig\d', r'FIGURE \d', r'^Abstract$', r'^Methods$', 
        r'^Results$', r'^Discussion$', r'^Conclusions$', r'^Introduction$',
        r'Manuscript received', r'Address for correspondence', r'Abbreviations and Acronyms',
        r'What is the clinical question', r'What is the main finding',
        r'From the', r'Berne Cardiovascular Research Center', r'Division of Cardiology'
    ]
    
    for pattern in coversheet_patterns:
        if re.match(pattern, text.strip(), re.IGNORECASE):
            return True
    
    # Check for metadata-like content (key-value pairs)
    if ':' in text and len(text.split(':')[0]) < 40 and len(text.split(':')[0]) > 2:
        parts = text.split(':', 1)
        first_part = parts[0].strip()
        if first_part.isupper() or first_part.replace('-', '').isupper():
            return True
        if any(keyword in first_part.lower() for keyword in ['date', 'author', 'email', 'address', 'organization']):
            return True
    
    # Check for author affiliation lines
    if re.match(r'^[a-z]\^', text.strip(), re.IGNORECASE):
        return True
    
    return False

def remove_hyperlink_from_run(run):
    """Remove hyperlink from a run by clearing its formatting"""
    try:
        # Clear any hyperlink field
        if hasattr(run, '_element'):
            parent = run._element.getparent()
            if parent is not None:
                # Remove hyperlink formatting
                run.font.color.rgb = RGBColor(0, 0, 0)  # Change to black
                run.font.underline = False
    except:
        pass

def remove_character_styles(paragraph):
    """Remove all character styles from a paragraph, keep only plain text"""
    for run in paragraph.runs:
        try:
            # Reset font to default
            run.font.bold = False
            run.font.italic = False
            run.font.underline = False
            run.font.strike = False
            
            # Set color to black
            run.font.color.rgb = RGBColor(0, 0, 0)
            
            # Set font size to default (11)
            run.font.size = Pt(11)
            
            # Remove hyperlink formatting
            remove_hyperlink_from_run(run)
        except:
            pass

def clean_paragraph_text(text):
    """Remove character styles and formatting markers from text"""
    if not text:
        return text
    
    # Remove XML/HTML tags
    text = re.sub(r'<[^>]+>', '', text)
    
    # Remove anchor markers
    text = re.sub(r'\{#.*?\}', '', text)
    
    # Remove superscript markers like [^a^] [^b^]
    text = re.sub(r'\[\^[^\]]+\^\]', '', text)
    
    # Remove ORCID markers
    text = re.sub(r'\[ORCID\].*?\]', '', text)
    
    # Remove comment markers
    text = re.sub(r'<!--.*?-->', '', text)
    
    # Remove Q markers
    text = re.sub(r'<!--Q\d:.*?-->', '', text)
    
    # Remove special character markers
    text = re.sub(r'\\<![\\w\\s]*?\\>', '', text)
    
    # Remove superscript numbers like ^1^ ^2^
    text = re.sub(r'\^\d+\^', '', text)
    
    # Remove markdown bold/italic markers
    text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
    text = re.sub(r'\*([^*]+)\*', r'\1', text)
    
    # Remove extra whitespace
    text = re.sub(r'\s+', ' ', text).strip()
    
    return text

def clean_document(doc, ignore_coversheet=True):
    """
    Clean the document by:
    1. Removing coversheet content
    2. Unlinking hyperlinks
    3. Removing character styles
    4. Cleaning text formatting
    """
    # Process all paragraphs
    paragraphs_to_remove = []
    
    for idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        
        # Check if should remove coversheet content
        if ignore_coversheet and is_coversheet_content(text):
            paragraphs_to_remove.append(paragraph)
            continue
        
        # Remove character styles
        remove_character_styles(paragraph)
        
        # Clean the text content
        if text:
            # Get the cleaned text
            cleaned_text = clean_paragraph_text(text)
            
            # Replace paragraph text with cleaned version if changed
            if cleaned_text != text:
                paragraph.clear()
                if cleaned_text:  # Only add if not empty
                    paragraph.add_run(cleaned_text)
    
    # Remove coversheet paragraphs (from bottom to top to avoid index issues)
    for paragraph in reversed(paragraphs_to_remove):
        try:
            p = paragraph._element
            p.getparent().remove(p)
        except:
            pass
    
    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs_to_remove_cell = []
                for paragraph in cell.paragraphs:
                    text = paragraph.text.strip()
                    
                    if ignore_coversheet and is_coversheet_content(text):
                        paragraphs_to_remove_cell.append(paragraph)
                        continue
                    
                    remove_character_styles(paragraph)
                    
                    if text:
                        cleaned_text = clean_paragraph_text(text)
                        if cleaned_text != text:
                            paragraph.clear()
                            if cleaned_text:
                                paragraph.add_run(cleaned_text)
                
                # Remove coversheet paragraphs from cells
                for paragraph in reversed(paragraphs_to_remove_cell):
                    try:
                        p = paragraph._element
                        p.getparent().remove(p)
                    except:
                        pass
    
    return doc

def create_cleaned_copy(original_path, cleaned_path, ignore_coversheet=True):
    """
    Create a cleaned copy of the document
    """
    # Load original document
    doc = Document(original_path)
    
    # Clean the document
    doc = clean_document(doc, ignore_coversheet)
    
    # Save cleaned copy
    doc.save(cleaned_path)
    return cleaned_path

def extract_clean_paragraphs(doc):
    """Extract cleaned paragraphs from document"""
    paragraphs = []
    
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            paragraphs.append(text)
    
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text = paragraph.text.strip()
                    if text:
                        paragraphs.append(text)
    
    return paragraphs

def compare_documents_with_cleaning(doc1_path, doc2_path, output_path):
    """
    Compare two documents after cleaning both
    """
    # Create temporary cleaned copies
    temp_old_path = os.path.join(COMPARE_FOLDER, "temp_old_cleaned.docx")
    temp_new_path = os.path.join(COMPARE_FOLDER, "temp_new_cleaned.docx")
    
    try:
        print(f"    Creating cleaned copy of OLD document...")
        create_cleaned_copy(doc1_path, temp_old_path, ignore_coversheet=False)
        
        print(f"    Creating cleaned copy of NEW document...")
        create_cleaned_copy(doc2_path, temp_new_path, ignore_coversheet=True)
        
        # Load cleaned documents
        doc_old = Document(temp_old_path)
        doc_new = Document(temp_new_path)
        
        # Extract cleaned paragraphs
        old_paragraphs = extract_clean_paragraphs(doc_old)
        new_paragraphs = extract_clean_paragraphs(doc_new)
        
        print(f"    OLD paragraphs (after cleaning): {len(old_paragraphs)}")
        print(f"    NEW paragraphs (after cleaning): {len(new_paragraphs)}")
        
        # Create comparison document
        doc_compare = Document()
        
        # Add title
        title = doc_compare.add_heading(f'Document Comparison Report', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add timestamp
        timestamp = doc_compare.add_paragraph(f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        timestamp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add note about cleaning
        note = doc_compare.add_paragraph()
        note.add_run('Note: ').bold = True
        note.add_run('The following has been removed/excluded from comparison:')
        note.runs[1].italic = True
        doc_compare.add_paragraph('• Coversheet content and metadata', style='List Bullet')
        doc_compare.add_paragraph('• Hyperlinks (converted to plain text)', style='List Bullet')
        doc_compare.add_paragraph('• Character styles (bold, italic, underline, colors)', style='List Bullet')
        doc_compare.add_paragraph('• Formatting markers and tags', style='List Bullet')
        
        doc_compare.add_paragraph()
        
        # Add legend
        legend = doc_compare.add_paragraph()
        legend.add_run('Legend: ').bold = True
        legend.add_run('   ')
        red_run = legend.add_run('Deletions (from OLD document)')
        red_run.font.color.rgb = RGBColor(255, 0, 0)
        red_run.font.strike = True
        legend.add_run('   |   ')
        blue_run = legend.add_run('Insertions (into NEW document)')
        blue_run.font.color.rgb = RGBColor(0, 0, 255)
        blue_run.font.bold = True
        
        doc_compare.add_paragraph()
        doc_compare.add_paragraph('─' * 80)
        
        # Compare paragraphs
        differ = difflib.SequenceMatcher(None, old_paragraphs, new_paragraphs)
        
        changes_count = {'deletions': 0, 'insertions': 0, 'unchanged': 0}
        line_num = 1
        
        for tag, i1, i2, j1, j2 in differ.get_opcodes():
            if tag == 'equal':
                for idx in range(i1, i2):
                    if old_paragraphs[idx]:
                        changes_count['unchanged'] += 1
                        p = doc_compare.add_paragraph()
                        line_run = p.add_run(f"[{line_num}] ")
                        line_run.font.color.rgb = RGBColor(128, 128, 128)
                        line_run.font.size = Pt(8)
                        content_run = p.add_run(old_paragraphs[idx])
                        content_run.font.color.rgb = RGBColor(0, 0, 0)
                        content_run.font.size = Pt(11)
                        line_num += 1
                        
            elif tag == 'delete':
                changes_count['deletions'] += (i2 - i1)
                for idx in range(i1, i2):
                    if old_paragraphs[idx]:
                        p = doc_compare.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✗ ")
                        marker_run.font.color.rgb = RGBColor(255, 0, 0)
                        marker_run.font.bold = True
                        content_run = p.add_run(old_paragraphs[idx])
                        content_run.font.color.rgb = RGBColor(255, 0, 0)
                        content_run.font.strike = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [DELETED]")
                        note_run.font.color.rgb = RGBColor(255, 0, 0)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
                        
            elif tag == 'insert':
                changes_count['insertions'] += (j2 - j1)
                for idx in range(j1, j2):
                    if new_paragraphs[idx]:
                        p = doc_compare.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✓ ")
                        marker_run.font.color.rgb = RGBColor(0, 0, 255)
                        marker_run.font.bold = True
                        content_run = p.add_run(new_paragraphs[idx])
                        content_run.font.color.rgb = RGBColor(0, 0, 255)
                        content_run.font.bold = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [INSERTED]")
                        note_run.font.color.rgb = RGBColor(0, 0, 255)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
                        
            elif tag == 'replace':
                changes_count['deletions'] += (i2 - i1)
                changes_count['insertions'] += (j2 - j1)
                
                for idx in range(i1, i2):
                    if old_paragraphs[idx]:
                        p = doc_compare.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✗ ")
                        marker_run.font.color.rgb = RGBColor(255, 0, 0)
                        marker_run.font.bold = True
                        content_run = p.add_run(old_paragraphs[idx])
                        content_run.font.color.rgb = RGBColor(255, 0, 0)
                        content_run.font.strike = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [REPLACED - DELETED]")
                        note_run.font.color.rgb = RGBColor(255, 0, 0)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
                        
                for idx in range(j1, j2):
                    if new_paragraphs[idx]:
                        p = doc_compare.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✓ ")
                        marker_run.font.color.rgb = RGBColor(0, 0, 255)
                        marker_run.font.bold = True
                        content_run = p.add_run(new_paragraphs[idx])
                        content_run.font.color.rgb = RGBColor(0, 0, 255)
                        content_run.font.bold = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [REPLACED - INSERTED]")
                        note_run.font.color.rgb = RGBColor(0, 0, 255)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
        
        # Add summary
        doc_compare.add_page_break()
        
        summary_title = doc_compare.add_heading('COMPARISON SUMMARY', 1)
        summary_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Statistics table
        stats_table = doc_compare.add_table(rows=5, cols=2)
        stats_table.style = 'Light Grid Accent 1'
        
        stats_table.cell(0, 0).text = 'Metric'
        stats_table.cell(0, 1).text = 'Count'
        stats_table.cell(1, 0).text = 'Total Deletions'
        stats_table.cell(1, 1).text = str(changes_count['deletions'])
        stats_table.cell(2, 0).text = 'Total Insertions'
        stats_table.cell(2, 1).text = str(changes_count['insertions'])
        stats_table.cell(3, 0).text = 'Unchanged Paragraphs'
        stats_table.cell(3, 1).text = str(changes_count['unchanged'])
        stats_table.cell(4, 0).text = 'Total Changes'
        stats_table.cell(4, 1).text = str(changes_count['deletions'] + changes_count['insertions'])
        
        doc_compare.add_paragraph()
        
        # Quality assessment
        total_changes = changes_count['deletions'] + changes_count['insertions']
        quality_score = max(0, 100 - (total_changes * 2))
        
        quality_para = doc_compare.add_paragraph()
        quality_para.add_run('Quality Assessment: ').bold = True
        
        if quality_score >= 80:
            score_run = quality_para.add_run(f'{quality_score:.0f}% - HIGH QUALITY')
            score_run.font.color.rgb = RGBColor(0, 128, 0)
            score_run.bold = True
            quality_para.add_run(' (Minimal changes required)')
        elif quality_score >= 50:
            score_run = quality_para.add_run(f'{quality_score:.0f}% - MEDIUM QUALITY')
            score_run.font.color.rgb = RGBColor(255, 165, 0)
            score_run.bold = True
            quality_para.add_run(' (Some changes needed)')
        else:
            score_run = quality_para.add_run(f'{quality_score:.0f}% - LOW QUALITY')
            score_run.font.color.rgb = RGBColor(255, 0, 0)
            score_run.bold = True
            quality_para.add_run(' (Significant revisions required)')
        
        # Footer
        footer = doc_compare.add_paragraph()
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer.add_run('─' * 60).font.size = Pt(8)
        footer.add_run(f'\nGenerated by Document Comparison Tool')
        footer.runs[1].italic = True
        footer.runs[1].font.size = Pt(9)
        footer.add_run(f' | {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        footer.runs[2].italic = True
        footer.runs[2].font.size = Pt(9)
        
        # Save comparison document
        doc_compare.save(output_path)
        
        return True, changes_count, quality_score
        
    except Exception as e:
        print(f"    Error in comparison: {str(e)}")
        import traceback
        traceback.print_exc()
        return False, {'deletions': 0, 'insertions': 0, 'unchanged': 0}, 0
        
    finally:
        # Clean up temporary files
        try:
            if os.path.exists(temp_old_path):
                os.remove(temp_old_path)
            if os.path.exists(temp_new_path):
                os.remove(temp_new_path)
        except:
            pass

def generate_html_report(base_name, changes_count, quality_score, compare_filename):
    """Generate HTML report for the comparison"""
    
    deleted_count = changes_count.get('deletions', 0)
    inserted_count = changes_count.get('insertions', 0)
    unchanged_count = changes_count.get('unchanged', 0)
    total_changes = deleted_count + inserted_count
    total_paragraphs = deleted_count + inserted_count + unchanged_count
    
    quality_level = "High" if quality_score >= 80 else "Medium" if quality_score >= 50 else "Low"
    quality_class = "quality-high" if quality_score >= 80 else "quality-medium" if quality_score >= 50 else "quality-low"
    
    html_content = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Document Comparison Report - {base_name}</title>
    <style>
        body {{
            font-family: 'Segoe UI', Arial, sans-serif;
            margin: 20px;
            background: #f5f5f5;
        }}
        .container {{
            max-width: 1000px;
            margin: auto;
            background: white;
            padding: 20px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }}
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            margin-bottom: 20px;
            border-radius: 8px;
        }}
        .header h2 {{
            margin: 0 0 10px 0;
        }}
        .cleaning-note {{
            background: #fff3cd;
            border-left: 4px solid #ffc107;
            padding: 12px;
            margin: 15px 0;
            border-radius: 4px;
        }}
        .legend {{
            background: #f8f9fa;
            padding: 12px;
            margin: 15px 0;
            border-radius: 4px;
            border: 1px solid #dee2e6;
        }}
        .legend-item {{
            display: inline-block;
            margin-right: 20px;
            padding: 5px 10px;
        }}
        .deletion-legend {{
            color: #dc3545;
            text-decoration: line-through;
            font-weight: bold;
        }}
        .insertion-legend {{
            color: #0066cc;
            font-weight: bold;
        }}
        .summary-cards {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin: 20px 0;
        }}
        .card {{
            background: white;
            padding: 15px;
            border-radius: 8px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
            text-align: center;
            border-top: 3px solid;
        }}
        .card-deletions {{ border-top-color: #dc3545; }}
        .card-insertions {{ border-top-color: #0066cc; }}
        .card-unchanged {{ border-top-color: #28a745; }}
        .card-quality {{ border-top-color: #ffc107; }}
        .card-number {{
            font-size: 32px;
            font-weight: bold;
            margin: 10px 0;
        }}
        .card-deletions .card-number {{ color: #dc3545; }}
        .card-insertions .card-number {{ color: #0066cc; }}
        .card-unchanged .card-number {{ color: #28a745; }}
        .quality-badge {{
            display: inline-block;
            padding: 5px 12px;
            border-radius: 20px;
            font-size: 14px;
            font-weight: bold;
            margin-top: 10px;
        }}
        .quality-high {{
            background: #28a745;
            color: white;
        }}
        .quality-medium {{
            background: #ffc107;
            color: #333;
        }}
        .quality-low {{
            background: #dc3545;
            color: white;
        }}
        .info-box {{
            background: #e7f3ff;
            padding: 15px;
            margin: 15px 0;
            border-radius: 4px;
            border-left: 4px solid #2196F3;
        }}
        .button {{
            background-color: #28a745;
            color: white;
            padding: 10px 20px;
            text-decoration: none;
            border-radius: 5px;
            display: inline-block;
            margin: 5px;
            border: none;
            cursor: pointer;
        }}
        .button:hover {{
            background-color: #218838;
        }}
        .button-back {{
            background-color: #2196F3;
        }}
        .button-back:hover {{
            background-color: #0b7dda;
        }}
        hr {{
            margin: 20px 0;
            border: 0;
            border-top: 1px solid #dee2e6;
        }}
        .file-info {{
            background: #f8f9fa;
            padding: 10px;
            margin: 10px 0;
            border-radius: 4px;
            font-family: monospace;
            font-size: 12px;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h2>📄 Document Quality Review Report</h2>
            <p><strong>File:</strong> {base_name}</p>
            <p><strong>Comparison Date:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
        </div>
        
        <div class="cleaning-note">
            <strong>🧹 Document Cleaning Applied:</strong><br>
            • Coversheet content and metadata removed<br>
            • Hyperlinks unlinked (converted to plain text)<br>
            • Character styles removed (bold, italic, underline, colors)<br>
            • Formatting markers and tags stripped
        </div>
        
        <div class="legend">
            <strong>Legend:</strong>
            <span class="legend-item"><span class="deletion-legend">✗ Red with Strikethrough</span> = Deleted from OLD document</span>
            <span class="legend-item"><span class="insertion-legend">✓ Blue Bold</span> = Inserted into NEW document</span>
        </div>
        
        <div class="summary-cards">
            <div class="card card-deletions">
                <h3>📉 Deletions</h3>
                <div class="card-number">{deleted_count}</div>
                <div>paragraphs removed</div>
                <small>({(deleted_count / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-insertions">
                <h3>📈 Insertions</h3>
                <div class="card-number">{inserted_count}</div>
                <div>paragraphs added</div>
                <small>({(inserted_count / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-unchanged">
                <h3>✅ Unchanged</h3>
                <div class="card-number">{unchanged_count}</div>
                <div>paragraphs unchanged</div>
                <small>({(unchanged_count / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-quality">
                <h3>⭐ Quality Score</h3>
                <div class="card-number">{quality_score:.0f}%</div>
                <div class="quality-badge quality-{quality_level.lower()}">{quality_level} Quality</div>
            </div>
        </div>
        
        <div class="info-box">
            <strong>📊 Detailed Statistics:</strong><br>
            • Total Changes: {total_changes}<br>
            • Total Paragraphs Analyzed: {total_paragraphs}<br>
            • Change Rate: {((total_changes / total_paragraphs) * 100) if total_paragraphs > 0 else 0:.1f}%<br>
            • Deletion Rate: {(deleted_count / total_changes * 100) if total_changes > 0 else 0:.1f}% of changes<br>
            • Insertion Rate: {(inserted_count / total_changes * 100) if total_changes > 0 else 0:.1f}% of changes
        </div>
        
        <div class="file-info">
            <strong>📁 Generated File:</strong><br>
            • Comparison DOCX: <strong>{compare_filename}</strong><br>
            • Location: {COMPARE_FOLDER}
        </div>
        
        <hr>
        
        <div style="text-align: center; margin-top: 30px;">
            <a href="{compare_filename}" class="button" download>📥 Download Comparison DOCX</a>
            <a href="main_report.html" class="button button-back">📊 Back to Dashboard</a>
            <button onclick="window.print()" class="button button-back">🖨️ Print Report</button>
        </div>
    </div>
</body>
</html>"""
    
    return html_content

def generate_main_dashboard(all_results):
    """Generate main dashboard HTML with all comparisons"""
    report_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total = len(all_results)
    success = sum(1 for r in all_results if r['status'] == 'success')
    missing = sum(1 for r in all_results if r['status'] == 'missing')
    errors = sum(1 for r in all_results if r['status'] == 'error')
    
    # Calculate overall quality score
    quality_scores = [r['quality_score'] for r in all_results if r['status'] == 'success' and 'quality_score' in r]
    avg_quality = sum(quality_scores) / len(quality_scores) if quality_scores else 0
    overall_quality = "High" if avg_quality >= 80 else "Medium" if avg_quality >= 50 else "Low"
    
    html_template = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Document Quality Dashboard</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 20px; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; }}
        .dashboard {{ max-width: 1400px; margin: 0 auto; }}
        .header {{ background: white; padding: 30px; border-radius: 10px; margin-bottom: 20px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }}
        h1 {{ color: #333; margin-bottom: 10px; }}
        .report-date {{ color: #666; margin-bottom: 20px; }}
        .summary-cards {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 20px; margin-bottom: 30px; }}
        .card {{ background: white; padding: 20px; border-radius: 10px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); text-align: center; }}
        .card h3 {{ color: #666; font-size: 14px; margin-bottom: 10px; }}
        .card .number {{ font-size: 36px; font-weight: bold; }}
        .card.success .number {{ color: #28a745; }}
        .card.missing .number {{ color: #dc3545; }}
        .card.quality .number {{ color: #17a2b8; }}
        table {{ width: 100%; border-collapse: collapse; background-color: white; border-radius: 10px; overflow: hidden; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }}
        th {{ background-color: #4CAF50; color: white; padding: 15px; text-align: left; }}
        td {{ padding: 12px 15px; border-bottom: 1px solid #ddd; }}
        tr:hover {{ background-color: #f5f5f5; }}
        .view-link {{ background-color: #2196F3; color: white; padding: 8px 15px; text-decoration: none; border-radius: 5px; font-size: 12px; display: inline-block; }}
        .view-link:hover {{ background-color: #0b7dda; }}
        .missing {{ color: #dc3545; font-weight: bold; }}
        .quality-badge {{ display: inline-block; padding: 3px 8px; border-radius: 3px; font-size: 11px; font-weight: bold; }}
        .quality-high {{ background: #28a745; color: white; }}
        .quality-medium {{ background: #ffc107; color: #333; }}
        .quality-low {{ background: #dc3545; color: white; }}
        .refresh-btn {{ background-color: #2196F3; color: white; padding: 10px 20px; border: none; border-radius: 5px; cursor: pointer; margin-bottom: 20px; }}
        .refresh-btn:hover {{ background-color: #0b7dda; }}
        .footer {{ text-align: center; margin-top: 30px; color: white; }}
        .note-info {{ background: #e3f2fd; padding: 12px; border-radius: 5px; margin-bottom: 20px; color: #1976d2; }}
    </style>
    <script>
        function refreshDashboard() {{ location.reload(); }}
    </script>
</head>
<body>
    <div class="dashboard">
        <div class="header">
            <h1>📊 Document Quality Review Dashboard</h1>
            <div class="report-date">Generated: {report_time}</div>
            <button class="refresh-btn" onclick="refreshDashboard()">🔄 Refresh Dashboard</button>
        </div>
        
        <div class="note-info">
            <strong>🧹 Document Cleaning Applied Before Comparison:</strong><br>
            • Coversheet content and metadata removed • Hyperlinks unlinked • Character styles removed • Formatting markers stripped
        </div>
        
        <div class="summary-cards">
            <div class="card"><h3>Total Documents</h3><div class="number">{total}</div></div>
            <div class="card success"><h3>Successfully Compared</h3><div class="number">{success}</div></div>
            <div class="card missing"><h3>Missing/Errors</h3><div class="number">{missing + errors}</div></div>
            <div class="card quality"><h3>Overall Quality Score</h3><div class="number">{avg_quality:.1f}%</div></div>
        </div>
        
        <table>
            <thead>
                <tr><th>File Name</th><th>Date</th><th>Size (KB)</th><th>Quality</th><th>Status</th><th>Action</th></tr>
            </thead>
            <tbody>"""
    
    for result in all_results:
        if result['status'] == 'success':
            quality_score = result.get('quality_score', 0)
            quality_level = "High" if quality_score >= 80 else "Medium" if quality_score >= 50 else "Low"
            quality_display = f'<span class="quality-badge quality-{quality_level.lower()}">{quality_score:.0f}%</span>'
            actions = f'<a href="{result["report_name"]}" class="view-link" target="_blank">🔍 View Report</a>'
            status_text = '<span style="color: #28a745;">✓ Completed</span>'
        elif result['status'] == 'missing':
            quality_display = '<span style="color: #999;">N/A</span>'
            actions = '<span class="missing">⚠️ Missing in OLD Folder</span>'
            status_text = '<span class="missing">Missing</span>'
        else:
            quality_display = '<span style="color: #999;">N/A</span>'
            actions = '<span class="missing">❌ Error</span>'
            status_text = '<span class="missing">Error</span>'
        
        html_template += f"""
            <tr>
                <td>{result.get('original_file', 'N/A')[:60]}</td>
                <td>{result.get('date', 'N/A')}</td>
                <td>{result.get('size_kb', 0)}</td>
                <td>{quality_display}</td>
                <td>{status_text}</td>
                <td>{actions}</td>
            </tr>"""
    
    html_template += f"""
            </tbody>
        </table>
        <div class="footer">
            <p>✅ Click "View Report" to see detailed statistics and download the comparison DOCX file</p>
            <p>📊 Quality Score: Higher scores indicate fewer changes between documents</p>
            <p>🧹 All documents are cleaned before comparison (coversheet removed, hyperlinks unlinked, styles removed)</p>
        </div>
    </div>
</body>
</html>"""
    
    return html_template

def main():
    print("\n" + "=" * 80)
    print("📄 DOCUMENT COMPARISON WITH AUTOMATIC CLEANING")
    print("=" * 80)
    print(f"📁 OLD Folder (Original): {OLD_FOLDER}")
    print(f"📁 NEW Folder (Revised): {NEW_FOLDER}")
    print(f"📁 Output Folder: {COMPARE_FOLDER}")
    print("\n🧹 Cleaning Operations:")
    print("   • Removing coversheet content and metadata")
    print("   • Unlinking hyperlinks")
    print("   • Removing character styles (bold, italic, underline, colors)")
    print("   • Stripping formatting markers and tags")
    print("=" * 80 + "\n")
    
    # Get all files
    old_files = [f for f in os.listdir(OLD_FOLDER) if f.endswith('.docx') and not f.startswith('~$')]
    new_files = [f for f in os.listdir(NEW_FOLDER) if f.endswith('.docx') and not f.startswith('~$')]
    
    print(f"📑 Found {len(old_files)} file(s) in OLD folder")
    print(f"📑 Found {len(new_files)} file(s) in NEW folder\n")
    
    # Create mapping for NEW files
    new_file_map = {}
    for new_file in new_files:
        base_name = extract_base_filename(new_file)
        new_file_map[base_name] = new_file
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    all_results = []
    successful = 0
    failed = 0
    
    for idx, old_file in enumerate(old_files, 1):
        base_name = extract_base_filename(old_file)
        
        print(f"{'=' * 80}")
        print(f"[{idx}/{len(old_files)}] Processing: {base_name}")
        
        old_path = os.path.join(OLD_FOLDER, old_file)
        
        # Find matching file in NEW folder
        if base_name not in new_file_map:
            print(f"  ⚠️ WARNING: No matching file found in NEW folder for {base_name}")
            all_results.append({
                'status': 'missing',
                'original_file': old_file,
                'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'size_kb': 0,
                'quality_score': 0
            })
            failed += 1
            continue
        
        new_file = new_file_map[base_name]
        new_path = os.path.join(NEW_FOLDER, new_file)
        
        print(f"  OLD File: {old_file}")
        print(f"  NEW File: {new_file}")
        
        try:
            # Generate comparison filename
            compare_filename = f"compare_{base_name}_{timestamp}.docx"
            compare_path = os.path.join(COMPARE_FOLDER, compare_filename)
            
            print(f"\n  🔄 Cleaning and comparing documents...")
            
            # Compare documents with cleaning
            success, changes_count, quality_score = compare_documents_with_cleaning(
                old_path, new_path, compare_path
            )
            
            if success:
                print(f"  ✅ Comparison DOCX saved: {compare_filename}")
                print(f"     📊 Statistics:")
                print(f"        - Deletions: {changes_count['deletions']} (red with strikeout)")
                print(f"        - Insertions: {changes_count['insertions']} (blue)")
                print(f"        - Unchanged: {changes_count['unchanged']}")
                print(f"        - Quality Score: {quality_score:.0f}%")
                
                # Generate HTML report
                print(f"\n  🔄 Generating HTML report...")
                html_content = generate_html_report(
                    base_name, changes_count, quality_score, compare_filename
                )
                
                report_filename = f"report_{base_name}_{timestamp}.html"
                report_path = os.path.join(REPORT_FOLDER, report_filename)
                
                with open(report_path, 'w', encoding='utf-8') as f:
                    f.write(html_content)
                
                size_kb = get_file_size_kb(report_path)
                
                all_results.append({
                    'status': 'success',
                    'report_name': report_filename,
                    'original_file': new_file,
                    'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'size_kb': size_kb,
                    'quality_score': quality_score
                })
                
                successful += 1
                print(f"  ✅ HTML report generated: {report_filename} ({size_kb} KB)")
            else:
                print(f"  ✗ Failed to compare documents")
                all_results.append({
                    'status': 'error',
                    'original_file': new_file,
                    'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'size_kb': 0,
                    'quality_score': 0
                })
                failed += 1
                
        except Exception as e:
            print(f"  ❌ ERROR: {str(e)}")
            import traceback
            traceback.print_exc()
            all_results.append({
                'status': 'error',
                'original_file': new_file,
                'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'size_kb': 0,
                'quality_score': 0
            })
            failed += 1
    
    # Generate main dashboard
    print(f"\n{'=' * 80}")
    print("📊 Generating Main Quality Dashboard...")
    print("=" * 80)
    
    main_html_content = generate_main_dashboard(all_results)
    main_report_path = os.path.join(REPORT_FOLDER, "main_report.html")
    
    with open(main_report_path, 'w', encoding='utf-8') as f:
        f.write(main_html_content)
    
    print(f"✅ Main dashboard saved: {main_report_path}")
    
    # Print summary
    print(f"\n{'=' * 80}")
    print("📈 PROCESSING SUMMARY")
    print("=" * 80)
    print(f"✅ Successfully compared: {successful}")
    print(f"⚠️  Missing files: {sum(1 for r in all_results if r['status'] == 'missing')}")
    print(f"❌ Errors: {sum(1 for r in all_results if r['status'] == 'error')}")
    print(f"\n📁 Generated files location: {COMPARE_FOLDER}")
    print(f"   - Comparison DOCX files: {successful} file(s)")
    print(f"   - HTML Reports: {successful} file(s)")
    print(f"   - Main Dashboard: main_report.html")
    
    # Auto-open dashboard
    print(f"\n{'=' * 80}")
    print("🌐 Opening Quality Dashboard in browser...")
    print("=" * 80)
    
    dashboard_url = f"file:///{main_report_path.replace(chr(92), '/')}"
    
    try:
        webbrowser.open(dashboard_url)
        print("✅ Dashboard opened in your default web browser")
        print(f"\n📝 Share this path with your team:")
        print(f"   {main_report_path}")
    except Exception as e:
        print(f"⚠️ Could not open browser: {e}")
        print(f"📁 Please manually open: {main_report_path}")
    
    print(f"\n{'=' * 80}")
    print("✨ Process Complete! ✨")
    print("=" * 80)

if __name__ == "__main__":
    try:
        import docx
        print("✅ python-docx found.")
    except ImportError:
        print("📦 Installing python-docx...")
        import subprocess
        subprocess.check_call(['pip', 'install', 'python-docx'])
        import docx
    
    main()