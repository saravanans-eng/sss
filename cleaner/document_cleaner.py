"""
Document cleaner - removes coversheet, styles, metadata
Preserves and integrates existing cleaning logic from the original system
"""
import re
from pathlib import Path
from typing import List, Tuple
from docx import Document
from docx.shared import Pt, RGBColor
import config
from utils.logger import get_logger

logger = get_logger()


class DocumentCleaner:
    """Clean DOCX documents by removing coversheet, styles, and metadata"""
    
    def __init__(
        self,
        remove_coversheet: bool = config.REMOVE_COVERSHEET,
        remove_hyperlinks: bool = config.REMOVE_HYPERLINKS,
        remove_styles: bool = config.REMOVE_CHARACTER_STYLES,
        remove_markers: bool = config.REMOVE_FORMATTING_MARKERS,
        patterns: List[str] = config.COVERSHEET_PATTERNS
    ):
        """
        Initialize cleaner.
        
        Args:
            remove_coversheet: Remove coversheet content
            remove_hyperlinks: Remove hyperlink formatting
            remove_styles: Remove character styles (bold, italic, etc.)
            remove_markers: Remove formatting markers and tags
            patterns: List of regex patterns for coversheet detection
        """
        self.remove_coversheet = remove_coversheet
        self.remove_hyperlinks = remove_hyperlinks
        self.remove_styles = remove_styles
        self.remove_markers = remove_markers
        self.coversheet_patterns = [re.compile(pattern, re.IGNORECASE) for pattern in patterns]
    
    def clean_file(self, input_path: Path, output_path: Path) -> Tuple[bool, str]:
        """
        Clean a DOCX file and save to output.
        
        Args:
            input_path: Path to input DOCX file
            output_path: Path to save cleaned DOCX file
        
        Returns:
            Tuple of (success, message)
        """
        try:
            logger.info(f"Loading document: {input_path.name}")
            doc = Document(input_path)
            
            logger.debug(f"Original paragraphs: {len(doc.paragraphs)}")
            
            # Clean the document
            doc = self._clean_document(doc)
            
            logger.debug(f"Cleaned paragraphs: {len(doc.paragraphs)}")
            
            # Save cleaned document
            output_path.parent.mkdir(parents=True, exist_ok=True)
            doc.save(output_path)
            
            logger.info(f"Cleaned document saved: {output_path.name}")
            return True, "Document cleaned successfully"
        
        except Exception as e:
            logger.error(f"Error cleaning document: {e}")
            return False, str(e)
    
    def _clean_document(self, doc: Document) -> Document:
        """
        Internal method to clean document content.
        
        Args:
            doc: DOCX Document object
        
        Returns:
            Cleaned Document object
        """
        # Process paragraphs
        paragraphs_to_remove = []
        
        for paragraph in doc.paragraphs:
            text = paragraph.text.strip()
            
            # Check if should remove (coversheet content)
            if self.remove_coversheet and self._is_coversheet_content(text):
                paragraphs_to_remove.append(paragraph)
                continue
            
            # Remove character styles
            if self.remove_styles:
                self._remove_character_styles(paragraph)
            
            # Clean text content
            if text and self.remove_markers:
                cleaned_text = self._clean_paragraph_text(text)
                if cleaned_text != text:
                    paragraph.clear()
                    if cleaned_text:
                        paragraph.add_run(cleaned_text)
        
        # Remove marked paragraphs (from bottom to top to avoid index issues)
        for paragraph in reversed(paragraphs_to_remove):
            try:
                p = paragraph._element
                p.getparent().remove(p)
                logger.debug("Removed coversheet paragraph")
            except Exception as e:
                logger.warning(f"Could not remove paragraph: {e}")
        
        # Process tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    paragraphs_to_remove_cell = []
                    
                    for paragraph in cell.paragraphs:
                        text = paragraph.text.strip()
                        
                        if self.remove_coversheet and self._is_coversheet_content(text):
                            paragraphs_to_remove_cell.append(paragraph)
                            continue
                        
                        if self.remove_styles:
                            self._remove_character_styles(paragraph)
                        
                        if text and self.remove_markers:
                            cleaned_text = self._clean_paragraph_text(text)
                            if cleaned_text != text:
                                paragraph.clear()
                                if cleaned_text:
                                    paragraph.add_run(cleaned_text)
                    
                    # Remove coversheet paragraphs from cells
                    for paragraph in reversed(paragraphs_to_remove_cell):
                        try:
                            p = paragraph._element
                            p.getparent().remove(p)
                        except Exception as e:
                            logger.debug(f"Could not remove cell paragraph: {e}")
        
        return doc
    
    def _is_coversheet_content(self, text: str) -> bool:
        """
        Check if text is coversheet content.
        
        Args:
            text: Text to check
        
        Returns:
            True if coversheet content, False otherwise
        """
        if not text or not text.strip():
            return False
        
        # Check against patterns
        for pattern in self.coversheet_patterns:
            if pattern.search(text):
                return True
        
        # Check for metadata-like content (key-value pairs)
        if ':' in text:
            parts = text.split(':', 1)
            first_part = parts[0].strip()
            
            # Check if looks like metadata key
            if len(first_part) < 40 and len(first_part) > 2:
                if first_part.isupper() or first_part.replace('-', '').isupper():
                    return True
                
                if any(kw in first_part.lower() for kw in ['date', 'author', 'email', 'address', 'organization']):
                    return True
        
        # Check for author affiliation lines
        if re.match(r'^[a-z]\^', text.strip(), re.IGNORECASE):
            return True
        
        return False
    
    def _remove_character_styles(self, paragraph) -> None:
        """Remove character styles from a paragraph"""
        for run in paragraph.runs:
            try:
                run.font.bold = False
                run.font.italic = False
                run.font.underline = False
                run.font.strike = False
                run.font.color.rgb = RGBColor(0, 0, 0)
                run.font.size = Pt(11)
                logger.debug("Removed character styles from run")
            except Exception as e:
                logger.debug(f"Could not remove style: {e}")
    
    def _clean_paragraph_text(self, text: str) -> str:
        """
        Remove formatting markers and tags from text.
        
        Args:
            text: Text to clean
        
        Returns:
            Cleaned text
        """
        if not text:
            return text
        
        # Remove XML/HTML tags
        text = re.sub(r'<[^>]+>', '', text)
        
        # Remove anchor markers
        text = re.sub(r'\{#.*?\}', '', text)
        
        # Remove superscript markers
        text = re.sub(r'\[\^[^\]]+\^\]', '', text)
        
        # Remove ORCID markers
        text = re.sub(r'\[ORCID\].*?\]', '', text)
        
        # Remove comment markers
        text = re.sub(r'<!--.*?-->', '', text)
        
        # Remove Q markers
        text = re.sub(r'<!--Q\d:.*?-->', '', text)
        
        # Remove special character markers
        text = re.sub(r'\\<![\\w\\s]*?\\>', '', text)
        
        # Remove superscript numbers
        text = re.sub(r'\^\d+\^', '', text)
        
        # Remove markdown bold/italic
        text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
        text = re.sub(r'\*([^*]+)\*', r'\1', text)
        
        # Remove extra whitespace
        text = re.sub(r'\s+', ' ', text).strip()
        
        return text
    
    def extract_paragraphs(self, doc: Document) -> List[str]:
        """
        Extract cleaned paragraphs from document.
        
        Args:
            doc: DOCX Document object
        
        Returns:
            List of paragraph texts
        """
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


def clean_document(input_path: Path, output_path: Path) -> bool:
    """
    Convenience function to clean a document.
    
    Args:
        input_path: Input DOCX path
        output_path: Output DOCX path
    
    Returns:
        True if successful, False otherwise
    """
    cleaner = DocumentCleaner()
    success, message = cleaner.clean_file(input_path, output_path)
    
    if not success:
        logger.error(f"Failed to clean document: {message}")
    
    return success
