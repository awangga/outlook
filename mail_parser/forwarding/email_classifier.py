"""Email classification module.

This module provides functionality to classify emails based on their headers
and subject lines. It supports two main types:
- OPERATIONAL: Regular operational emails
- JOB_ERROR: Job error notifications
"""

import re
from typing import Dict, Optional, List
import logging

from ..types.email_types import EmailType

logger = logging.getLogger(__name__)


class EmailClassifier:
    """Classifies emails based on headers and subject patterns.
    
    This class uses configurable tags and patterns to determine
    the type of email message.
    """
    
    def __init__(
        self,
        job_error_tags: Optional[List[str]] = None,
        operational_tags: Optional[List[str]] = None,
        job_error_patterns: Optional[List[str]] = None,
        operational_patterns: Optional[List[str]] = None
    ):
        """Initialize email classifier.
        
        Args:
            job_error_tags: List of tags/keywords that indicate job errors
            operational_tags: List of tags/keywords that indicate operational emails
            job_error_patterns: List of regex patterns for job errors
            operational_patterns: List of regex patterns for operational emails
        """
        # Default tags for job errors
        self.job_error_tags = job_error_tags or [
            "[ERROR]",
            "[FAILED]",
            "[FAILURE]",
            "[JOB_ERROR]",
            "[JOB_FAILED]",
            "[The job failed.]",  # SQL Server Job System format
            "[The job failed]",   # SQL Server Job System format (without dot)
            "ERROR:",
            "FAILED:",
            "ОШИБКА",
            "ОШИБКА ДЖОБА",
            "ДЖОБ УПАЛ",
            "JOB ERROR",
            "JOB FAILED",
            "THE JOB FAILED"
        ]
        
        # Default tags for operational emails
        self.operational_tags = operational_tags or [
            "[OPERATIONAL]",
            "[OP]",
            "[INFO]",
            "[NOTIFICATION]",
            "ОПЕРАЦИОННОЕ",
            "ОПЕРАЦИЯ",
            "УВЕДОМЛЕНИЕ"
        ]
        
        # Default regex patterns for job errors
        self.job_error_patterns = job_error_patterns or [
            r"(?i)error.*job",
            r"(?i)job.*error",
            r"(?i)job.*failed",
            r"(?i)failed.*job",
            r"(?i)the job failed",  # SQL Server Job System
            r"(?i)\[the job failed",  # SQL Server Job System with brackets
            r"(?i)sql server job system",  # SQL Server Job System indicator
            r"(?i)status:\s*failed",  # STATUS: Failed in body
            r"(?i)status:\s+failed",  # STATUS:  Failed (with extra space)
            r"(?i)ошибка.*джоб",
            r"(?i)джоб.*ошибка",
            r"(?i)джоб.*упал",
        ]
        
        # Default regex patterns for operational emails
        self.operational_patterns = operational_patterns or [
            r"(?i)operational",
            r"(?i)операционн",
            r"(?i)notification",
            r"(?i)уведомление",
        ]
        
        # Compile regex patterns (including body status patterns)
        self._compiled_job_error_patterns = [
            re.compile(pattern) for pattern in self.job_error_patterns
        ]
        self._compiled_operational_patterns = [
            re.compile(pattern) for pattern in self.operational_patterns
        ]
        # Compile status failed patterns for body checking (hoisted from classify method)
        self._compiled_status_failed_patterns = [
            re.compile(r"(?i)status:\s*failed"),
            re.compile(r"(?i)status:\s+failed"),
            re.compile(r"(?i)the job failed"),
        ]
    
    def classify(self, email_data: Dict) -> EmailType:
        """Classify an email based on its headers, subject, and body.
        
        Args:
            email_data: Dictionary containing email data with at least 'subject' key.
                       Can also include 'headers' dict and 'body' for detailed analysis.
        
        Returns:
            EmailType enum value indicating the classified type
        """
        subject = email_data.get("subject", "").strip()
        body = email_data.get("body", "").strip()
        headers = email_data.get("headers", {})
        
        # Combine subject and body for analysis
        full_text = f"{subject} {body}".strip()
        
        if not subject:
            logger.warning("Email has no subject, classifying as UNKNOWN")
            return EmailType.UNKNOWN
        
        # Check subject for tags
        subject_upper = subject.upper()
        
        # First, check for explicit tags in subject
        for tag in self.job_error_tags:
            if tag.upper() in subject_upper:
                logger.debug(f"Classified as JOB_ERROR by tag '{tag}' in subject: {subject}")
                return EmailType.JOB_ERROR
        
        for tag in self.operational_tags:
            if tag.upper() in subject_upper:
                logger.debug(f"Classified as OPERATIONAL by tag '{tag}' in subject: {subject}")
                return EmailType.OPERATIONAL
        
        # Check regex patterns in subject
        for pattern in self._compiled_job_error_patterns:
            if pattern.search(subject):
                logger.debug(f"Classified as JOB_ERROR by pattern in subject: {subject}")
                return EmailType.JOB_ERROR
        
        for pattern in self._compiled_operational_patterns:
            if pattern.search(subject):
                logger.debug(f"Classified as OPERATIONAL by pattern in subject: {subject}")
                return EmailType.OPERATIONAL
        
        # Check body for job error indicators (e.g., "STATUS: Failed")
        if body:
            body_upper = body.upper()
            # Check for STATUS: Failed patterns in body (using pre-compiled patterns)
            for pattern in self._compiled_status_failed_patterns:
                if pattern.search(body):
                    logger.debug(f"Classified as JOB_ERROR by pattern in body: STATUS: Failed")
                    return EmailType.JOB_ERROR
            
            # Also check tags in body
            for tag in self.job_error_tags:
                if tag.upper() in body_upper:
                    logger.debug(f"Classified as JOB_ERROR by tag '{tag}' in body")
                    return EmailType.JOB_ERROR
        
        # Check headers if available
        if headers:
            # Check X-Mail-Type header (custom header)
            mail_type = headers.get("X-Mail-Type", "").upper()
            if mail_type == "JOB_ERROR":
                return EmailType.JOB_ERROR
            elif mail_type == "OPERATIONAL":
                return EmailType.OPERATIONAL
            
            # Check other headers
            for header_name, header_value in headers.items():
                if isinstance(header_value, str):
                    header_upper = header_value.upper()
                    for tag in self.job_error_tags:
                        if tag.upper() in header_upper:
                            return EmailType.JOB_ERROR
                    for tag in self.operational_tags:
                        if tag.upper() in header_upper:
                            return EmailType.OPERATIONAL
        
        logger.debug(f"Could not classify email, defaulting to UNKNOWN: {subject}")
        return EmailType.UNKNOWN
    
    def is_job_error(self, email_data: Dict) -> bool:
        """Check if email is a job error.
        
        Args:
            email_data: Dictionary containing email data
        
        Returns:
            True if email is classified as job error
        """
        return self.classify(email_data) == EmailType.JOB_ERROR
    
    def is_operational(self, email_data: Dict) -> bool:
        """Check if email is operational.
        
        Args:
            email_data: Dictionary containing email data
        
        Returns:
            True if email is classified as operational
        """
        return self.classify(email_data) == EmailType.OPERATIONAL

