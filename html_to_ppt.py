#!/usr/bin/env python3
"""
HTML to PowerPoint Converter - Main Application
Simple command-line interface for converting HTML files to PowerPoint.
"""

import os
import sys
import argparse
from html_to_ppt_converter import HTMLToPPTConverter


def main():
    """Main entry point for the application."""
    parser = argparse.ArgumentParser(
        description='Convert HTML files to PowerPoint presentations',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python html_to_ppt.py input.html output.pptx
  python html_to_ppt.py example.html presentation.pptx
  
The converter supports:
  - Headings (h1-h6)
  - Paragraphs
  - Lists (ordered and unordered)
  - Tables
  - Images (local and remote URLs)
        """
    )
    
    parser.add_argument(
        'input_file',
        help='Path to the input HTML file'
    )
    
    parser.add_argument(
        'output_file',
        help='Path for the output PowerPoint file (.pptx)'
    )
    
    parser.add_argument(
        '-v', '--verbose',
        action='store_true',
        help='Enable verbose output'
    )
    
    args = parser.parse_args()
    
    # Validate input file
    if not os.path.exists(args.input_file):
        print(f"Error: Input file '{args.input_file}' not found.")
        sys.exit(1)
    
    if not args.input_file.lower().endswith(('.html', '.htm')):
        print("Warning: Input file doesn't have .html or .htm extension.")
    
    # Validate output file
    if not args.output_file.lower().endswith('.pptx'):
        print("Warning: Output file should have .pptx extension. Adding it automatically.")
        args.output_file += '.pptx'
    
    # Check if output file exists
    if os.path.exists(args.output_file):
        response = input(f"Output file '{args.output_file}' already exists. Overwrite? (y/n): ")
        if response.lower() != 'y':
            print("Operation cancelled.")
            sys.exit(0)
    
    # Convert
    try:
        if args.verbose:
            print(f"Converting '{args.input_file}' to '{args.output_file}'...")
        
        converter = HTMLToPPTConverter()
        converter.convert(args.input_file, args.output_file)
        
        if args.verbose:
            print("Conversion completed successfully!")
        
    except Exception as e:
        print(f"Error during conversion: {str(e)}")
        if args.verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
