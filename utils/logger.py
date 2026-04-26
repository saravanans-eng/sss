"""
Logging utility for the Document Comparison Pipeline
"""
import logging
import sys
from pathlib import Path
from typing import Optional
import config


class PipelineLogger:
    """Centralized logger for the pipeline"""
    
    _instance: Optional['PipelineLogger'] = None
    
    def __new__(cls) -> 'PipelineLogger':
        """Ensure singleton pattern"""
        if cls._instance is None:
            cls._instance = super().__new__(cls)
            cls._instance._initialized = False
        return cls._instance
    
    def __init__(self) -> None:
        """Initialize logger with file and console handlers"""
        if self._initialized:
            return
        
        self._initialized = True
        
        # Create logger
        self.logger = logging.getLogger("DocumentComparison")
        self.logger.setLevel(getattr(logging, config.LOG_LEVEL))
        
        # Ensure logs folder exists
        config.LOGS_FOLDER.mkdir(parents=True, exist_ok=True)
        
        # Create formatters
        formatter = logging.Formatter(config.LOG_FORMAT)
        
        # File handler
        file_handler = logging.FileHandler(config.LOG_FILE, encoding='utf-8')
        file_handler.setLevel(getattr(logging, config.LOG_LEVEL))
        file_handler.setFormatter(formatter)
        self.logger.addHandler(file_handler)
        
        # Console handler
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(getattr(logging, config.LOG_LEVEL))
        console_handler.setFormatter(formatter)
        self.logger.addHandler(console_handler)
    
    def get_logger(self) -> logging.Logger:
        """Get the logger instance"""
        return self.logger
    
    def info(self, message: str) -> None:
        """Log info level"""
        self.logger.info(message)
    
    def debug(self, message: str) -> None:
        """Log debug level"""
        self.logger.debug(message)
    
    def warning(self, message: str) -> None:
        """Log warning level"""
        self.logger.warning(message)
    
    def error(self, message: str) -> None:
        """Log error level"""
        self.logger.error(message)
    
    def critical(self, message: str) -> None:
        """Log critical level"""
        self.logger.critical(message)


def get_logger() -> logging.Logger:
    """Get a logger instance"""
    return PipelineLogger().get_logger()
