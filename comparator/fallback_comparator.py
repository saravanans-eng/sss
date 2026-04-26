"""
Fallback comparator - Python-based diff using difflib with multiple granularity levels
Preserves existing logic and enhances with sentence/word-level diff
"""
import difflib
from pathlib import Path
from typing import Tuple, List, Dict, Optional
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import config
from cleaner.document_cleaner import DocumentCleaner
from utils.logger import get_logger

logger = get_logger()


class FallbackComparator:
    """Python-based document comparison using difflib with enhanced granularity"""
    
    def __init__(self, granularity: str = config.DIFF_GRANULARITY):
        """
        Initialize fallback comparator.
        
        Args:
            granularity: PARAGRAPH, SENTENCE, or WORD
        """
        self.granularity = granularity.upper()
        if self.granularity not in ['PARAGRAPH', 'SENTENCE', 'WORD']:
            logger.warning(f"Invalid granularity {granularity}, using PARAGRAPH")
            self.granularity = 'PARAGRAPH'
        
        self.cleaner = DocumentCleaner()
    
    def compare(
        self,
        old_path: Path,
        new_path: Path,
        output_path: Path
    ) -> Tuple[bool, Dict[str, any], Optional[str]]:
        """
        Compare two documents using difflib (fallback method).
        
        Args:
            old_path: Path to original document
            new_path: Path to revised document
            output_path: Path to save comparison document
        
        Returns:
            Tuple of (success, metadata, error_message)
        """
        try:
            logger.info(f"Starting fallback comparison (granularity: {self.granularity})...")
            
            # Load and clean documents
            logger.debug("Loading documents...")
            old_doc = Document(old_path)
            new_doc = Document(new_path)
            
            # Extract paragraphs
            old_paragraphs = self.cleaner.extract_paragraphs(old_doc)
            new_paragraphs = self.cleaner.extract_paragraphs(new_doc)
            
            logger.info(f"Old paragraphs: {len(old_paragraphs)}, New paragraphs: {len(new_paragraphs)}")
            
            # Convert to desired granularity
            if self.granularity == 'PARAGRAPH':
                old_units = old_paragraphs
                new_units = new_paragraphs
            elif self.granularity == 'SENTENCE':
                old_units = self._split_to_sentences(old_paragraphs)
                new_units = self._split_to_sentences(new_paragraphs)
            else:  # WORD
                old_units = self._split_to_words(old_paragraphs)
                new_units = self._split_to_words(new_paragraphs)
            
            logger.debug(f"Units after granularity conversion - Old: {len(old_units)}, New: {len(new_units)}")
            
            # Create comparison document
            output_path.parent.mkdir(parents=True, exist_ok=True)
            doc_compare = self._create_comparison_document(
                old_units, new_units, old_paragraphs[0] if old_paragraphs else "Comparison"
            )
            
            # Save comparison document
            doc_compare.save(output_path)
            logger.info(f"Comparison document saved: {output_path.name}")
            
            metadata = {
                'comparison_docx': output_path.name,
                'comparison_pdf': None,
                'comparison_html': None,
                'method': f'Python Fallback ({self.granularity})',
                'tracked_changes': False,
                'granularity': self.granularity
            }
            
            return True, metadata, None
        
        except Exception as e:
            logger.error(f"Fallback comparison failed: {e}")
            import traceback
            logger.debug(traceback.format_exc())
            return False, {}, str(e)
    
    def _split_to_sentences(self, paragraphs: List[str]) -> List[str]:
        """
        Split paragraphs into sentences.
        
        Args:
            paragraphs: List of paragraph strings
        
        Returns:
            List of sentence strings
        """
        sentences = []
        
        for paragraph in paragraphs:
            # Simple sentence split on period, question mark, exclamation
            parts = paragraph.split('. ')
            for part in parts:
                part = part.strip()
                if part:
                    # Add period back if not present
                    if not part.endswith(('.', '?', '!')):
                        part += '.'
                    sentences.append(part)
        
        logger.debug(f"Split into {len(sentences)} sentences")
        return sentences
    
    def _split_to_words(self, paragraphs: List[str]) -> List[str]:
        """
        Split paragraphs into words.
        
        Args:
            paragraphs: List of paragraph strings
        
        Returns:
            List of word strings
        """
        words = []
        
        for paragraph in paragraphs:
            para_words = paragraph.split()
            words.extend(para_words)
        
        logger.debug(f"Split into {len(words)} words")
        return words
    
    def _create_comparison_document(
        self,
        old_units: List[str],
        new_units: List[str],
        title: str = "Document Comparison"
    ) -> Document:
        """
        Create DOCX comparison document.
        
        Args:
            old_units: Old units (paragraphs/sentences/words)
            new_units: New units (paragraphs/sentences/words)
            title: Document title
        
        Returns:
            DOCX Document object
        """
        doc = Document()
        
        # Add title
        title_para = doc.add_heading('Document Comparison Report', 0)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add metadata
        timestamp = doc.add_paragraph(f'Generated: {Path(__file__).parent.parent.name}')
        timestamp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add granularity info
        doc.add_paragraph(f'Comparison Granularity: {self.granularity}')
        
        # Add legend
        legend = doc.add_paragraph()
        legend.add_run('Legend: ').bold = True
        legend.add_run('   ')
        red_run = legend.add_run('Deletions (red strikethrough)')
        red_run.font.color.rgb = RGBColor(255, 0, 0)
        red_run.font.strike = True
        legend.add_run('   |   ')
        blue_run = legend.add_run('Insertions (blue bold)')
        blue_run.font.color.rgb = RGBColor(0, 0, 255)
        blue_run.font.bold = True
        
        doc.add_paragraph('─' * 80)
        
        # Compare using difflib
        differ = difflib.SequenceMatcher(None, old_units, new_units)
        
        changes_count = {'deletions': 0, 'insertions': 0, 'unchanged': 0}
        line_num = 1
        
        for tag, i1, i2, j1, j2 in differ.get_opcodes():
            if tag == 'equal':
                for idx in range(i1, i2):
                    if old_units[idx]:
                        changes_count['unchanged'] += 1
                        p = doc.add_paragraph()
                        line_run = p.add_run(f"[{line_num}] ")
                        line_run.font.color.rgb = RGBColor(128, 128, 128)
                        line_run.font.size = Pt(8)
                        content_run = p.add_run(old_units[idx])
                        content_run.font.color.rgb = RGBColor(0, 0, 0)
                        content_run.font.size = Pt(11)
                        line_num += 1
            
            elif tag == 'delete':
                changes_count['deletions'] += (i2 - i1)
                for idx in range(i1, i2):
                    if old_units[idx]:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✗ ")
                        marker_run.font.color.rgb = RGBColor(255, 0, 0)
                        marker_run.font.bold = True
                        content_run = p.add_run(old_units[idx])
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
                    if new_units[idx]:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✓ ")
                        marker_run.font.color.rgb = RGBColor(0, 0, 255)
                        marker_run.font.bold = True
                        content_run = p.add_run(new_units[idx])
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
                    if old_units[idx]:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✗ ")
                        marker_run.font.color.rgb = RGBColor(255, 0, 0)
                        marker_run.font.bold = True
                        content_run = p.add_run(old_units[idx])
                        content_run.font.color.rgb = RGBColor(255, 0, 0)
                        content_run.font.strike = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [REPLACED - DELETED]")
                        note_run.font.color.rgb = RGBColor(255, 0, 0)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
                
                for idx in range(j1, j2):
                    if new_units[idx]:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Inches(0.3)
                        marker_run = p.add_run(f"[{line_num}] ✓ ")
                        marker_run.font.color.rgb = RGBColor(0, 0, 255)
                        marker_run.font.bold = True
                        content_run = p.add_run(new_units[idx])
                        content_run.font.color.rgb = RGBColor(0, 0, 255)
                        content_run.font.bold = True
                        content_run.font.size = Pt(11)
                        note_run = p.add_run(" [REPLACED - INSERTED]")
                        note_run.font.color.rgb = RGBColor(0, 0, 255)
                        note_run.font.size = Pt(9)
                        note_run.font.italic = True
                        line_num += 1
        
        # Add summary
        doc.add_page_break()
        
        summary_title = doc.add_heading('COMPARISON SUMMARY', 1)
        summary_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Statistics table
        stats_table = doc.add_table(rows=5, cols=2)
        stats_table.style = 'Light Grid Accent 1'
        
        stats_table.cell(0, 0).text = 'Metric'
        stats_table.cell(0, 1).text = 'Count'
        stats_table.cell(1, 0).text = 'Total Deletions'
        stats_table.cell(1, 1).text = str(changes_count['deletions'])
        stats_table.cell(2, 0).text = 'Total Insertions'
        stats_table.cell(2, 1).text = str(changes_count['insertions'])
        stats_table.cell(3, 0).text = 'Unchanged'
        stats_table.cell(3, 1).text = str(changes_count['unchanged'])
        stats_table.cell(4, 0).text = 'Total Changes'
        stats_table.cell(4, 1).text = str(changes_count['deletions'] + changes_count['insertions'])
        
        return doc
