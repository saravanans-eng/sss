"""
File utilities with retry logic and stability checks
"""
import os
import time
from pathlib import Path
from typing import Optional, Tuple
import config
from .logger import get_logger

logger = get_logger()


def wait_for_file_stability(
    filepath: Path,
    max_attempts: int = config.FILE_SIZE_STABILITY_CHECK_ATTEMPTS,
    check_interval: int = config.FILE_SIZE_STABILITY_CHECK_INTERVAL
) -> bool:
    """
    Wait for a file to stabilize (size not changing).
    
    Args:
        filepath: Path to the file
        max_attempts: Maximum number of size checks
        check_interval: Seconds between checks
    
    Returns:
        True if file is stable, False if timeout
    """
    if not filepath.exists():
        logger.warning(f"File does not exist: {filepath}")
        return False
    
    previous_size = -1
    
    for attempt in range(max_attempts):
        try:
            current_size = filepath.stat().st_size
            
            if current_size == previous_size:
                logger.debug(f"File stable: {filepath.name} ({current_size} bytes)")
                return True
            
            previous_size = current_size
            
            if attempt < max_attempts - 1:
                time.sleep(check_interval)
        
        except OSError as e:
            logger.warning(f"Error checking file size: {e}")
            time.sleep(check_interval)
    
    logger.warning(f"File stability timeout: {filepath.name}")
    return False


def get_file_size_kb(filepath: Path) -> float:
    """Get file size in KB"""
    if filepath.exists():
        size_bytes = filepath.stat().st_size
        return round(size_bytes / 1024, 1)
    return 0.0


def get_file_size_bytes(filepath: Path) -> int:
    """Get file size in bytes"""
    if filepath.exists():
        return filepath.stat().st_size
    return 0


def file_exists_with_retry(
    filepath: Path,
    max_retries: int = config.MAX_RETRIES_FILE_OPERATIONS,
    retry_delay: int = config.RETRY_DELAY_SECONDS
) -> bool:
    """
    Check if file exists with retry logic (useful for network paths).
    
    Args:
        filepath: Path to check
        max_retries: Number of retry attempts
        retry_delay: Seconds between retries
    
    Returns:
        True if file exists, False otherwise
    """
    for attempt in range(max_retries):
        try:
            if filepath.exists():
                logger.debug(f"File found: {filepath}")
                return True
            
            if attempt < max_retries - 1:
                time.sleep(retry_delay)
        
        except Exception as e:
            logger.warning(f"Error checking file existence (attempt {attempt + 1}): {e}")
            if attempt < max_retries - 1:
                time.sleep(retry_delay)
    
    logger.warning(f"File not found after {max_retries} attempts: {filepath}")
    return False


def copy_file_with_retry(
    source: Path,
    destination: Path,
    max_retries: int = config.MAX_RETRIES_FILE_OPERATIONS,
    retry_delay: int = config.RETRY_DELAY_SECONDS
) -> bool:
    """
    Copy file with retry logic.
    
    Args:
        source: Source file path
        destination: Destination file path
        max_retries: Number of retry attempts
        retry_delay: Seconds between retries
    
    Returns:
        True if successful, False otherwise
    """
    if not source.exists():
        logger.error(f"Source file not found: {source}")
        return False
    
    for attempt in range(max_retries):
        try:
            # Create destination folder if needed
            destination.parent.mkdir(parents=True, exist_ok=True)
            
            # Copy file
            with open(source, 'rb') as src:
                with open(destination, 'wb') as dst:
                    dst.write(src.read())
            
            logger.info(f"File copied: {source} -> {destination}")
            return True
        
        except Exception as e:
            logger.warning(f"Error copying file (attempt {attempt + 1}): {e}")
            if attempt < max_retries - 1:
                time.sleep(retry_delay)
    
    logger.error(f"Failed to copy file after {max_retries} attempts: {source}")
    return False


def delete_file_with_retry(
    filepath: Path,
    max_retries: int = config.MAX_RETRIES_FILE_OPERATIONS,
    retry_delay: int = config.RETRY_DELAY_SECONDS
) -> bool:
    """
    Delete file with retry logic.
    
    Args:
        filepath: File to delete
        max_retries: Number of retry attempts
        retry_delay: Seconds between retries
    
    Returns:
        True if successful or file doesn't exist, False otherwise
    """
    if not filepath.exists():
        return True
    
    for attempt in range(max_retries):
        try:
            filepath.unlink()
            logger.debug(f"File deleted: {filepath}")
            return True
        
        except Exception as e:
            logger.warning(f"Error deleting file (attempt {attempt + 1}): {e}")
            if attempt < max_retries - 1:
                time.sleep(retry_delay)
    
    logger.error(f"Failed to delete file after {max_retries} attempts: {filepath}")
    return False


def ensure_path_exists(filepath: Path) -> Path:
    """Ensure path exists, create if needed"""
    filepath.parent.mkdir(parents=True, exist_ok=True)
    return filepath


def cleanup_temp_files(temp_dir: Path, older_than_days: int = config.KEEP_TEMP_FILES_DAYS) -> int:
    """
    Clean up old temporary files.
    
    Args:
        temp_dir: Temporary directory to clean
        older_than_days: Delete files older than this
    
    Returns:
        Number of files deleted
    """
    if not temp_dir.exists():
        return 0
    
    import time as time_module
    current_time = time_module.time()
    cutoff_time = current_time - (older_than_days * 86400)
    deleted_count = 0
    
    try:
        for file in temp_dir.glob('**/*'):
            if file.is_file():
                file_time = file.stat().st_mtime
                if file_time < cutoff_time:
                    try:
                        file.unlink()
                        deleted_count += 1
                        logger.debug(f"Deleted temp file: {file}")
                    except Exception as e:
                        logger.warning(f"Could not delete temp file: {file}: {e}")
    
    except Exception as e:
        logger.error(f"Error during temp file cleanup: {e}")
    
    return deleted_count
