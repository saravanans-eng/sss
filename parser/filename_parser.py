"""
Filename parser for extracting JID and AID from document filenames
"""
import re
from typing import Optional, Tuple, Dict
from dataclasses import dataclass
import config
from utils.logger import get_logger

logger = get_logger()


@dataclass
class ParsedFilename:
    """Data class for parsed filename components"""
    original_filename: str
    jid: str  # Journal ID (letters)
    aid: str  # Article ID (8 digits)
    is_valid: bool
    error_message: Optional[str] = None
    base_name: Optional[str] = None
    
    def __str__(self) -> str:
        return f"JID={self.jid}, AID={self.aid}"


class FilenameParser:
    """Parse document filenames to extract JID and AID"""
    
    def __init__(self, pattern: str = config.FILENAME_PATTERN, strict: bool = config.FILENAME_PATTERN_STRICT):
        """
        Initialize parser.
        
        Args:
            pattern: Regex pattern for filename (JID_AID_)
            strict: If True, enforce strict validation
        """
        self.pattern = re.compile(pattern)
        self.strict = strict
    
    def parse(self, filename: str) -> ParsedFilename:
        """
        Parse filename and extract JID and AID.
        
        Expected format: [JID]_[AID]_tud_ACE_For_S100_Conversion.docx
        Example: JCHF_10310789_tud_ACE_For_S100_Conversion.docx
        
        Args:
            filename: The filename to parse (without path)
        
        Returns:
            ParsedFilename object with extracted components
        """
        # Remove extension
        name_without_ext = filename.rsplit('.', 1)[0]
        
        # Try to match pattern
        match = self.pattern.match(name_without_ext)
        
        if not match:
            error_msg = f"Filename does not match expected pattern: {filename}"
            logger.warning(f"Parse error: {error_msg}")
            return ParsedFilename(
                original_filename=filename,
                jid="",
                aid="",
                is_valid=False,
                error_message=error_msg,
                base_name=name_without_ext
            )
        
        jid = match.group(1)
        aid = match.group(2)
        
        # Validate
        if not self._validate(jid, aid):
            error_msg = f"Invalid JID or AID format: JID={jid}, AID={aid}"
            logger.warning(f"Validation error: {error_msg}")
            return ParsedFilename(
                original_filename=filename,
                jid=jid,
                aid=aid,
                is_valid=False,
                error_message=error_msg,
                base_name=name_without_ext
            )
        
        logger.debug(f"Successfully parsed: {filename} -> JID={jid}, AID={aid}")
        
        return ParsedFilename(
            original_filename=filename,
            jid=jid,
            aid=aid,
            is_valid=True,
            error_message=None,
            base_name=name_without_ext
        )
    
    def _validate(self, jid: str, aid: str) -> bool:
        """
        Validate JID and AID format.
        
        Args:
            jid: Journal ID (should be letters)
            aid: Article ID (should be 8 digits)
        
        Returns:
            True if valid, False otherwise
        """
        # JID should be letters only
        if not jid.isalpha():
            logger.debug(f"Invalid JID (not alphabetic): {jid}")
            return False
        
        # AID should be 8 digits
        if not (aid.isdigit() and len(aid) == 8):
            logger.debug(f"Invalid AID (not 8 digits): {aid}")
            return False
        
        return True
    
    def extract_base_name(self, filename: str) -> str:
        """
        Extract base filename by removing '_tud' and other suffixes.
        
        Args:
            filename: The filename
        
        Returns:
            Base filename
        """
        name_without_ext = filename.rsplit('.', 1)[0]
        base_name = name_without_ext.replace('_tud', '')
        return base_name
    
    def build_unc_path(self, jid: str, aid: str, filename: str = None) -> str:
        """
        Build UNC path to original file.
        
        Format: \\tnqfs01\CUTOOL\ELSEVIER\<JID><AID>\TUD_Output\<JID>_<AID>_tud.docx
        
        Args:
            jid: Journal ID
            aid: Article ID
            filename: Optional custom filename (defaults to <JID>_<AID>_tud.docx)
        
        Returns:
            Full UNC path
        """
        if filename is None:
            filename = f"{jid}_{aid}_tud.docx"
        
        # Construct UNC path
        unc_path = f"{config.UNC_BASE_PATH}\\{jid}{aid}\\TUD_Output\\{filename}"
        
        logger.debug(f"Built UNC path: {unc_path}")
        
        return unc_path


def parse_filename(filename: str) -> ParsedFilename:
    """
    Convenience function to parse a filename.
    
    Args:
        filename: Filename to parse
    
    Returns:
        ParsedFilename object
    """
    parser = FilenameParser()
    return parser.parse(filename)


def validate_filename(filename: str) -> Tuple[bool, Optional[str], Optional[str]]:
    """
    Validate filename and return JID/AID if valid.
    
    Args:
        filename: Filename to validate
    
    Returns:
        Tuple of (is_valid, jid, aid)
    """
    parser = FilenameParser()
    parsed = parser.parse(filename)
    
    if parsed.is_valid:
        return True, parsed.jid, parsed.aid
    
    return False, None, None
