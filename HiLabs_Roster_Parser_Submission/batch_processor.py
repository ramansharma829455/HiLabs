#!/usr/bin/env python3
"""
Batch processor for multiple roster emails
Processes all .eml files in a directory and outputs individual Excel files
"""

import os
import argparse
import logging
from pathlib import Path
from roster_parser import RosterParser

logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')
logger = logging.getLogger(__name__)

def batch_process(input_dir: str, template_path: str, output_dir: str) -> None:
    """Process all .eml files in a directory"""
    input_path = Path(input_dir)
    output_path = Path(output_dir)
    
    # Create output directory if it doesn't exist
    output_path.mkdir(parents=True, exist_ok=True)
    
    # Find all .eml files
    eml_files = list(input_path.glob("*.eml"))
    if not eml_files:
        logger.warning(f"No .eml files found in {input_dir}")
        return
    
    logger.info(f"Found {len(eml_files)} .eml files to process")
    
    parser = RosterParser()
    successful = 0
    failed = 0
    
    for eml_file in eml_files:
        try:
            # Generate output filename
            output_file = output_path / f"{eml_file.stem}_output.xlsx"
            
            logger.info(f"Processing {eml_file.name}")
            parser.parse_roster_email(str(eml_file), template_path, str(output_file))
            successful += 1
            
        except Exception as e:
            logger.error(f"Failed to process {eml_file.name}: {e}")
            failed += 1
    
    logger.info(f"Batch processing complete. Success: {successful}, Failed: {failed}")

def main():
    """Main function"""
    parser = argparse.ArgumentParser(description="Batch process roster emails")
    parser.add_argument("--input-dir", required=True, help="Directory containing .eml files")
    parser.add_argument("--template", required=True, help="Path to Excel template file")
    parser.add_argument("--output-dir", required=True, help="Output directory for Excel files")
    
    args = parser.parse_args()
    
    if not os.path.exists(args.input_dir):
        logger.error(f"Input directory not found: {args.input_dir}")
        return 1
    
    if not os.path.exists(args.template):
        logger.error(f"Template file not found: {args.template}")
        return 1
    
    batch_process(args.input_dir, args.template, args.output_dir)
    return 0

if __name__ == "__main__":
    import sys
    sys.exit(main())
