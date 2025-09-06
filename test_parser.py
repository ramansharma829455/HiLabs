#!/usr/bin/env python3
"""
Test runner for the roster parser
Tests against the provided sample files and validates output
"""

import os
import sys
import pandas as pd
from pathlib import Path
from roster_parser import RosterParser
import logging

logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')
logger = logging.getLogger(__name__)

def test_parser():
    """Test the parser with sample files"""
    base_dir = Path(__file__).parent
    template_path = base_dir / "templates" / "Output Format.xlsx"
    
    # Test files in input directory
    test_files = [
        "input/Sample-1.eml",
        "input/Sample-2.eml", 
        "input/Sample-3.eml"
    ]
    
    parser = RosterParser()
    
    for test_file in test_files:
        eml_path = base_dir / test_file
        if not eml_path.exists():
            logger.warning(f"Test file not found: {test_file}")
            continue
            
        output_path = base_dir / "output" / f"test_output_{Path(test_file).stem}.xlsx"
        
        try:
            logger.info(f"Testing with {test_file}")
            parser.parse_roster_email(str(eml_path), str(template_path), str(output_path))
            
            # Validate output
            df = pd.read_excel(output_path)
            logger.info(f"Generated {len(df)} records for {test_file}")
            logger.info(f"Columns: {list(df.columns)}")
            
            # Print first record for inspection
            if len(df) > 0:
                logger.info("First record:")
                for col in df.columns:
                    logger.info(f"  {col}: {df.iloc[0][col]}")
            
            print(f"✓ {test_file} processed successfully")
            
        except Exception as e:
            logger.error(f"✗ Failed to process {test_file}: {e}")
            return False
    
    return True

def compare_with_reference():
    """Compare output with reference for Sample-2"""
    base_dir = Path(__file__).parent
    reference_path = base_dir / "input" / "Sample Email Input and Output" / "Sample-2_Output.xlsx"
    test_output_path = base_dir / "output" / "test_output_Sample-2.xlsx"
    
    if not reference_path.exists() or not test_output_path.exists():
        logger.warning("Reference or test output not found for comparison")
        return
    
    try:
        ref_df = pd.read_excel(reference_path)
        test_df = pd.read_excel(test_output_path)
        
        logger.info("Comparison with reference output:")
        logger.info(f"Reference records: {len(ref_df)}")
        logger.info(f"Test records: {len(test_df)}")
        
        if len(ref_df) == len(test_df):
            logger.info("✓ Record count matches")
        else:
            logger.warning("✗ Record count mismatch")
        
        # Compare column structures
        ref_cols = set(ref_df.columns)
        test_cols = set(test_df.columns)
        
        if ref_cols == test_cols:
            logger.info("✓ Column structure matches")
        else:
            logger.warning(f"✗ Column mismatch. Missing: {ref_cols - test_cols}, Extra: {test_cols - ref_cols}")
            
    except Exception as e:
        logger.error(f"Error in comparison: {e}")

if __name__ == "__main__":
    print("HiLabs Hackathon 2025 - Roster Parser Test Suite")
    print("=" * 50)
    
    success = test_parser()
    
    if success:
        print("\n" + "=" * 50)
        print("All tests passed! 🎉")
        compare_with_reference()
    else:
        print("\n" + "=" * 50)
        print("Some tests failed! ❌")
        sys.exit(1)
