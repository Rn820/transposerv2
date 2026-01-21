#!/usr/bin/env python3
"""
Email Transposer - Production Version for Work
Reads Outlook emails from shared folder and adds rows to Excel table
ONLY ADDS ROWS - NEVER REPLACES EXISTING DATA
"""

import os
import re
import sys
import json
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any
from datetime import datetime
from email import policy
from email.parser import BytesParser
import warnings
warnings.filterwarnings('ignore')

# Minimal dependencies - only what's absolutely needed
try:
    from dateutil import parser as date_parser
    DATEUTIL_AVAILABLE = True
except ImportError:
    DATEUTIL_AVAILABLE = False
    print("WARNING: python-dateutil not installed. Date parsing may be limited.")

try:
    import win32com.client  # For Outlook .msg files
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    print("ERROR: openpyxl required. Install with: pip install openpyxl")
    sys.exit(1)

# Configure logging to file and console
log_file = Path(__file__).parent / 'email_transposer.log'
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_file),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class EmailParser:
    """Parse email files - supports both .eml and Outlook .msg files"""
    
    @staticmethod
    def parse_eml_file(email_path: Path) -> Dict[str, str]:
        """Parse .eml file"""
        try:
            with open(email_path, 'rb') as f:
                msg = BytesParser(policy=policy.default).parse(f)
            
            body = ""
            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == 'text/plain':
                        body = part.get_payload(decode=True).decode('utf-8', errors='ignore')
                        break
                    elif part.get_content_type() == 'text/html' and not body:
                        html_body = part.get_payload(decode=True).decode('utf-8', errors='ignore')
                        body = re.sub(r'<[^>]+>', '', html_body)
            else:
                body = msg.get_payload(decode=True).decode('utf-8', errors='ignore')
            
            return {
                'subject': msg.get('subject', ''),
                'from': msg.get('from', ''),
                'date': msg.get('date', ''),
                'body': body
            }
        except Exception as e:
            logger.error(f"Error parsing .eml file {email_path}: {e}")
            return {'subject': '', 'from': '', 'date': '', 'body': ''}
    
    @staticmethod
    def parse_msg_file(email_path: Path) -> Dict[str, str]:
        """Parse Outlook .msg file"""
        if not OUTLOOK_AVAILABLE:
            logger.warning("win32com not available. Cannot parse .msg files. Install pywin32")
            return {'subject': '', 'from': '', 'date': '', 'body': ''}
        
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            msg = outlook.CreateItemFromTemplate(str(email_path))
            
            return {
                'subject': msg.Subject or '',
                'from': msg.SenderName or '',
                'date': str(msg.ReceivedTime) if hasattr(msg, 'ReceivedTime') else '',
                'body': msg.Body or ''
            }
        except Exception as e:
            logger.error(f"Error parsing .msg file {email_path}: {e}")
            return {'subject': '', 'from': '', 'date': '', 'body': ''}
    
    @staticmethod
    def parse_email_file(email_path: Path) -> Dict[str, str]:
        """Parse email file - auto-detects .eml or .msg"""
        if email_path.suffix.lower() == '.msg':
            return EmailParser.parse_msg_file(email_path)
        else:
            return EmailParser.parse_eml_file(email_path)


class DataExtractor:
    """Sophisticated data extraction with multiple strategies"""
    
    def __init__(self):
        # Column semantics with extensive keyword matching
        self.column_patterns = {
            'Date': {
                'keywords': ['date', 'dated', 'day', 'when', 'time', 'updated', 'timestamp'],
                'patterns': [
                    r'\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b',
                    r'\b\d{4}[/-]\d{1,2}[/-]\d{1,2}\b',
                    r'\b\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4}\b',
                    r'\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{2,4}\b'
                ]
            },
            'Name': {
                'keywords': ['name', 'person', 'contact', 'who', 'from', 'sender', 'author'],
                'patterns': [
                    r'(?:Best|Regards|Thanks|Sincerely|Kind regards),?\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)',
                    r'(?:^|\n)\s*[-–—]\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)\s*$',
                    r'([A-Z][a-z]+\s+[A-Z][a-z]+)'
                ]
            },
            'Address': {
                'keywords': ['address', 'location', 'street', 'st', 'ave', 'avenue', 'road', 'rd', 'place'],
                'patterns': [
                    r'\*?\d+\s+[A-Z][a-z]+\s+(?:St|Street|Ave|Avenue|Rd|Road|Lane|Drive|Place|Boulevard|Blvd)[.,]?\s+[A-Z][a-z]+\*?',
                    r'\*?([A-Z][a-z]+\s+(?:Lane|Street|St|Avenue|Ave|Road|Rd|Place|Drive|Boulevard|Blvd))(?:,\s+([A-Z][a-z]+))?\*?',
                    r'\b\d+\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?\s+(?:St|Street|Ave|Avenue|Rd|Road|Lane|Drive|Place),?\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?\b'
                ]
            },
            'Description': {
                'keywords': ['description', 'summary', 'detail', 'note', 'comment', 'info', 'about'],
                'patterns': [
                    r'[Dd]escription[:\s]*([^\n]+)',
                    r'[Ss]ummary[:\s]*([^\n]+)',
                    r'[Dd]etail[s]?[:\s]*([^\n]+)'
                ]
            },
            'Probability': {
                'keywords': ['probability', 'prob', 'chance', 'percent', '%', 'likelihood'],
                'patterns': [
                    r'\*?\b(\d{1,3})\s*%\*?',
                    r'probability[:\s]*(\d{1,3})\s*%',
                    r'(\d{1,3})\s*percent'
                ]
            },
            'Progress': {
                'keywords': ['progress', 'status', 'state', 'stage', 'phase', 'condition'],
                'values': [
                    'sent out', 'completed', 'dead', 'under review', 'in progress',
                    'pending', 'approved', 'rejected', 'archived', 'draft', 'final',
                    'closed', 'active', 'on hold', 'cancelled', 'in negotiation'
                ]
            }
        }
        
        self.business_keywords = [
            'contract', 'proposal', 'draft', 'review', 'pricing', 'discussed',
            'prepared', 'materials', 'deliverables', 'approved', 'wrapped',
            'docs', 'compliance', 'client', 'counterparty', 'sign-off'
        ]
    
    def extract_date(self, text: str, body: str) -> Optional[str]:
        """Extract date with multiple strategies"""
        # Strategy 1: Explicit label
        label_pattern = r'[Dd]ate[:\s]+([^\n]+)'
        match = re.search(label_pattern, body)
        if match:
            try:
                if DATEUTIL_AVAILABLE:
                    parsed = date_parser.parse(match.group(1), fuzzy=True)
                    return parsed.strftime('%Y-%m-%d')
            except:
                pass
        
        # Strategy 2: Pattern matching
        for pattern in self.column_patterns['Date']['patterns']:
            matches = re.finditer(pattern, text, re.IGNORECASE)
            for match in matches:
                try:
                    if DATEUTIL_AVAILABLE:
                        parsed = date_parser.parse(match.group(), fuzzy=True)
                        return parsed.strftime('%Y-%m-%d')
                except:
                    continue
        
        return None
    
    def extract_address(self, text: str) -> Optional[str]:
        """Extract address"""
        # Strategy 1: Explicit label
        label_pattern = r'[Aa]ddress[:\s]+([^\n]+)'
        match = re.search(label_pattern, text)
        if match:
            addr = match.group(1).strip().strip('*')
            if len(addr) > 5:
                return addr
        
        # Strategy 2: Pattern matching
        addresses = []
        for pattern in self.column_patterns['Address']['patterns']:
            matches = re.finditer(pattern, text)
            for match in matches:
                addr = match.group().strip('*').strip()
                if len(addr) > 5 and addr not in addresses:
                    addresses.append(addr)
        
        return addresses[0] if addresses else None
    
    def extract_probability(self, text: str) -> Optional[str]:
        """Extract probability percentage"""
        # Strategy 1: Explicit label
        label_pattern = r'[Pp]robability[:\s]*(\d{1,3})\s*%'
        match = re.search(label_pattern, text)
        if match:
            prob = int(match.group(1))
            if 0 <= prob <= 100:
                return f"{prob}%"
        
        # Strategy 2: Pattern matching (use last mentioned)
        probabilities = []
        for pattern in self.column_patterns['Probability']['patterns']:
            matches = re.finditer(pattern, text)
            for match in matches:
                try:
                    prob = int(match.group(1))
                    if 0 <= prob <= 100:
                        probabilities.append(prob)
                except:
                    continue
        
        if probabilities:
            return f"{probabilities[-1]}%"  # Last mentioned is most current
        
        return None
    
    def extract_progress(self, text: str) -> Optional[str]:
        """Extract progress/status"""
        text_lower = text.lower()
        
        # Strategy 1: Explicit label
        for label in ['progress', 'status', 'state']:
            pattern = rf'[{label[0].upper()}{label[0]}]{label[1:]}[:\s]+([^\n]+)'
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                status_text = match.group(1).strip().lower()
                for value in self.column_patterns['Progress']['values']:
                    if value in status_text:
                        return value.title()
        
        # Strategy 2: Direct keyword matching
        for value in self.column_patterns['Progress']['values']:
            if value in text_lower:
                return value.title()
        
        return None
    
    def extract_description(self, text: str, body: str) -> Optional[str]:
        """Extract description"""
        # Strategy 1: Explicit labels
        for pattern in self.column_patterns['Description']['patterns']:
            match = re.search(pattern, body)
            if match:
                desc = match.group(1).strip()
                desc = re.sub(r'<[^>]+>', '', desc)  # Remove HTML
                desc = re.sub(r'\*+', '', desc)  # Remove markdown
                if len(desc) > 10:
                    return desc[:200]
        
        # Strategy 2: Business-relevant sentences
        clean_body = re.sub(r'^[A-Z][\w-]+:\s+.*$', '', body, flags=re.MULTILINE)
        sentences = re.split(r'[.!?\n]+', clean_body)
        
        for sentence in sentences:
            if len(sentence) > 30:
                sentence_lower = sentence.lower()
                keyword_count = sum(1 for kw in self.business_keywords if kw in sentence_lower)
                if keyword_count >= 1:
                    clean_sent = re.sub(r'\*+', '', sentence).strip()
                    return clean_sent[:200]
        
        return None
    
    def extract_name(self, email_body: str, sender: str) -> Optional[str]:
        """Extract name from signature or sender"""
        # Strategy 1: Signature patterns
        for pattern in self.column_patterns['Name']['patterns']:
            match = re.search(pattern, email_body, re.MULTILINE)
            if match:
                name = match.group(1).strip()
                if len(name) > 2 and name[0].isupper():
                    return name.split()[0]  # First name
        
        # Strategy 2: From sender field
        if sender:
            name_match = re.search(r'([A-Z][a-z]+\s+[A-Z][a-z]+)', sender)
            if name_match:
                return name_match.group(1).split()[0]
        
        return None
    
    def extract_all(self, email_content: Dict[str, str]) -> Dict[str, Optional[str]]:
        """Extract all data from email"""
        body = email_content['body']
        subject = email_content['subject']
        sender = email_content['from']
        
        full_text = f"{subject}\n{body}"
        
        return {
            'Date': self.extract_date(full_text, body),
            'Name': self.extract_name(body, sender),
            'Address': self.extract_address(full_text),
            'Description': self.extract_description(full_text, body),
            'Probability': self.extract_probability(full_text),
            'Progress': self.extract_progress(full_text)
        }


class ExcelTableManager:
    """Manages Excel table - ONLY ADDS ROWS, NEVER REPLACES"""
    
    def __init__(self, excel_path: Path):
        if not OPENPYXL_AVAILABLE:
            raise ImportError("openpyxl is required")
        
        self.excel_path = excel_path
        self.wb = None
        self.ws = None
        self.table = None
    
    def __enter__(self):
        self.open()
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()
    
    def open(self):
        """Open Excel file"""
        try:
            self.wb = openpyxl.load_workbook(self.excel_path, keep_vba=True)  # Preserve macros
            self.ws = self.wb.active
            
            # Find first table
            for table in self.ws.tables.values():
                self.table = table
                logger.info(f"Found table: {table.name}")
                break
            
            if not self.table:
                logger.warning("No Excel table found. Will use regular range.")
        except Exception as e:
            logger.error(f"Error opening Excel: {e}")
            raise
    
    def close(self):
        """Save and close Excel"""
        try:
            if self.wb:
                self.wb.save(self.excel_path)
                self.wb.close()
        except Exception as e:
            logger.error(f"Error closing Excel: {e}")
            raise
    
    def get_column_mapping(self) -> Dict[str, int]:
        """Map column names to indices (1-based)"""
        if self.table:
            # Get headers from table
            ref = self.table.ref
            start_col = openpyxl.utils.column_index_from_string(ref.split(':')[0])
            header_row = int(ref.split(':')[0][1:])
            
            headers = {}
            for i, cell in enumerate(self.ws[header_row], start=start_col):
                if cell.value:
                    headers[str(cell.value).strip()] = i
            return headers
        else:
            # Fallback: first row
            headers = {}
            for i, cell in enumerate(self.ws[1], start=1):
                if cell.value:
                    headers[str(cell.value).strip()] = i
            return headers
    
    def get_processed_count(self) -> int:
        """Count rows with data (to determine what's already processed)"""
        headers = self.get_column_mapping()
        name_col = headers.get('Name')
        address_col = headers.get('Address')
        
        if not name_col or not address_col:
            return 0
        
        count = 0
        if self.table:
            # Count data rows in table
            ref = self.table.ref
            data_start_row = int(ref.split(':')[0][1:]) + 1  # After header
            data_end_row = int(ref.split(':')[1][1:])
            
            for row_idx in range(data_start_row, data_end_row + 1):
                name_val = self.ws.cell(row_idx, name_col).value
                address_val = self.ws.cell(row_idx, address_col).value
                if name_val or address_val:
                    count += 1
        else:
            # Fallback: count from row 2 onwards
            for row_idx in range(2, self.ws.max_row + 1):
                name_val = self.ws.cell(row_idx, name_col).value
                address_val = self.ws.cell(row_idx, address_col).value
                if name_val or address_val:
                    count += 1
        
        return count
    
    def add_row(self, data: Dict[str, Any]) -> bool:
        """ADD a new row to the table - NEVER REPLACES EXISTING DATA"""
        try:
            headers = self.get_column_mapping()
            
            if self.table:
                # Get table range
                ref = self.table.ref
                start_col_str = ref.split(':')[0][0]  # Column letter
                end_col_str = ref.split(':')[1][0]    # Column letter
                header_row = int(ref.split(':')[0][1:])  # Row number
                last_data_row = int(ref.split(':')[1][1:])  # Last row number
                
                # Calculate column indices
                start_col = openpyxl.utils.column_index_from_string(start_col_str)
                end_col = openpyxl.utils.column_index_from_string(end_col_str)
                
                # New row goes AFTER the last data row
                new_row = last_data_row + 1
                
                # Insert row (this shifts existing rows down - SAFE)
                self.ws.insert_rows(new_row, 1)
                
                # Fill in data in the new row
                for column, value in data.items():
                    if column in headers:
                        col_idx = headers[column]
                        self.ws.cell(new_row, col_idx).value = value
                
                # Update table range to include the new row
                new_ref = f"{start_col_str}{header_row}:{end_col_str}{new_row}"
                self.table.ref = new_ref
                
                logger.info(f"Added row {new_row} to table {self.table.name}")
            else:
                # Fallback: add to next empty row (after last used row)
                next_row = self.ws.max_row + 1
                
                for column, value in data.items():
                    if column in headers:
                        col_idx = headers[column]
                        self.ws.cell(next_row, col_idx).value = value
                
                logger.info(f"Added row {next_row} (no table found)")
            
            return True
        except Exception as e:
            logger.error(f"Error adding row: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return False


class EmailTransposer:
    """Main orchestrator - ONLY ADDS ROWS, NEVER REPLACES"""
    
    def __init__(self, emails_folder: Path, excel_path: Path):
        self.emails_folder = Path(emails_folder)
        self.excel_path = Path(excel_path)
        self.parser = EmailParser()
        self.extractor = DataExtractor()
        
        # Track processed emails to avoid duplicates
        self.processed_file = self.excel_path.parent / '.processed_emails.json'
        self.processed_emails = self._load_processed_list()
    
    def _load_processed_list(self) -> set:
        """Load list of already processed emails"""
        try:
            if self.processed_file.exists():
                with open(self.processed_file, 'r') as f:
                    return set(json.load(f))
        except:
            pass
        return set()
    
    def _save_processed_list(self):
        """Save list of processed emails"""
        try:
            with open(self.processed_file, 'w') as f:
                json.dump(list(self.processed_emails), f)
        except Exception as e:
            logger.warning(f"Could not save processed list: {e}")
    
    def process_emails(self, process_all: bool = False) -> List[Dict[str, Any]]:
        """Process emails and extract data"""
        # Get all email files (.eml and .msg)
        email_files = list(self.emails_folder.glob('*.eml')) + list(self.emails_folder.glob('*.msg'))
        email_files = sorted(email_files)
        
        if not email_files:
            logger.warning(f"No email files found in {self.emails_folder}")
            return []
        
        logger.info(f"Found {len(email_files)} email files")
        
        # Filter to only new emails
        if not process_all:
            new_email_files = [f for f in email_files if str(f) not in self.processed_emails]
            logger.info(f"Already processed: {len(email_files) - len(new_email_files)}, New: {len(new_email_files)}")
        else:
            new_email_files = email_files
            logger.info("Processing all emails")
        
        if not new_email_files:
            logger.info("No new emails to process")
            return []
        
        extracted_data_list = []
        
        for i, email_file in enumerate(new_email_files, 1):
            logger.info(f"Processing {i}/{len(new_email_files)}: {email_file.name}")
            
            try:
                # Parse email
                email_content = self.parser.parse_email_file(email_file)
                
                # Extract data
                extracted_data = self.extractor.extract_all(email_content)
                extracted_data_list.append(extracted_data)
                
                # Mark as processed
                self.processed_emails.add(str(email_file))
                
                filled = sum(1 for v in extracted_data.values() if v is not None)
                logger.info(f"  Extracted {filled}/6 fields")
            except Exception as e:
                logger.error(f"Error processing {email_file.name}: {e}")
                continue
        
        # Save processed list
        self._save_processed_list()
        
        return extracted_data_list
    
    def add_to_excel(self, extracted_data_list: List[Dict[str, Any]]) -> bool:
        """Add rows to Excel table - ONLY ADDS, NEVER REPLACES"""
        if not extracted_data_list:
            logger.warning("No data to add")
            return False
        
        try:
            with ExcelTableManager(self.excel_path) as excel:
                for data in extracted_data_list:
                    success = excel.add_row(data)
                    if not success:
                        logger.error(f"Failed to add row for {data.get('Name', 'unknown')}")
                        return False
                
                logger.info(f"Successfully added {len(extracted_data_list)} rows")
                return True
        except Exception as e:
            logger.error(f"Error adding to Excel: {e}")
            return False
    
    def run(self, process_all: bool = False) -> bool:
        """Main execution"""
        logger.info("="*60)
        logger.info("Email Transposer - Production Version")
        logger.info("="*60)
        
        # Process emails
        extracted_data_list = self.process_emails(process_all=process_all)
        
        if not extracted_data_list:
            logger.info("No new data to process")
            return True
        
        # Add to Excel (ONLY ADDS ROWS)
        success = self.add_to_excel(extracted_data_list)
        
        if success:
            logger.info("="*60)
            logger.info("✓ PROCESSING COMPLETE!")
            logger.info("="*60)
            logger.info(f"Added {len(extracted_data_list)} new rows to Excel table")
        
        return success


def main():
    """Main entry point"""
    import argparse
    
    parser = argparse.ArgumentParser(description='Email Transposer - Add emails to Excel table')
    parser.add_argument('--emails', type=str, default='Emails',
                       help='Path to emails folder (default: Emails)')
    parser.add_argument('--excel', type=str, required=True,
                       help='Path to Excel file (REQUIRED)')
    parser.add_argument('--all', action='store_true',
                       help='Process all emails (ignore processed list)')
    
    args = parser.parse_args()
    
    if not Path(args.excel).exists():
        logger.error(f"Excel file not found: {args.excel}")
        sys.exit(1)
    
    if not Path(args.emails).exists():
        logger.error(f"Emails folder not found: {args.emails}")
        sys.exit(1)
    
    # Create transposer
    transposer = EmailTransposer(
        emails_folder=Path(args.emails),
        excel_path=Path(args.excel)
    )
    
    # Run
    success = transposer.run(process_all=args.all)
    
    sys.exit(0 if success else 1)


if __name__ == '__main__':
    main()
