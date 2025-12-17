# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is an Excel data processing web application (`excel-data-processor`) that processes score card files and integrates them with summary and tracker data. The application extracts specific data from score card Excel files, matches them with summary data, performs calculations, and appends results to a tracker Excel file.

## Architecture

### Core Modules (modules/)
- **FileNameParser** (`fileNameParser.js`): Parses score card file names following the format `Amazon_LELI_{year}_{month_or_quarter}_{lob}_{pe_name}_A-LQA_{language_code}.xlsx`
- **ExcelDataExtractor** (`excelDataExtractor.js`): Handles Excel file reading, merged cell processing, and data extraction from specific worksheet locations
- **DataProcessor** (`dataProcessor.js`): Performs data matching, grouping, aggregation, and sorting logic between score card and summary data
- **languageMapping** (`languageMapping.js`): Contains predefined language pair to language code mappings

### Application Structure
- **Backend**: Express.js server (`server.js`) with file upload handling via Multer
- **Frontend**: Static web interface in `public/` with drag-and-drop file uploads
- **File Processing**: Uses both XLSX (for reading) and ExcelJS (for writing with format preservation)

## Common Development Commands

### Basic Operations
```bash
# Install dependencies
npm install

# Start the server (production)
npm start

# Start with auto-reload for development
npm run dev

# Access the application
# Open http://localhost:3000 in your browser
```

### File Management
The application processes files in the `uploads/` directory. Use the web interface or API endpoints to manage uploads.

## Key File Processing Flow

### Input Files Required
1. **summery.xlsx**: Contains LOB-based worksheets with translator, reviewer, and total_ice data
2. **score_card files**: Multiple Excel files with specific naming convention and Summary worksheets
3. **tracker.xlsx**: Target file where processed data gets appended to a specified worksheet

### Data Extraction Points
- **Score Card Files**:
  - E column: From Summary_{pe_name} worksheet, row 9, column B
  - I column: Calculated as (row 6, column I) / (row 5, column I), 2 decimal places
  - O column: From row 19, column B (text content)

### Data Processing Logic
- Parses file names to extract LOB, month/quarter, language code, and PE name
- Maps language pairs to language codes using predefined mapping
- Matches summary data based on LOB, batch, and language code
- Groups translators by total_ice and sorts by descending order (max 3)
- Extracts reviewer information (0 or 1 reviewer)
- Calculates total_ice sums

### Output Format
Results are appended to the tracker Excel file with these columns:
- A: LOB from filename
- B: Month/quarter from filename
- C: Complete score card filename
- D: Language code from filename
- E: Extracted data from B9 cell
- I: Calculated percentage (B6/B5)
- O: Text from B19 cell
- J, K, L: Top 3 translators (sorted by total_ice)
- M: Reviewer name
- N: Total_ice sum

## Error Handling Strategy

The application uses "fail-fast" processing:
- Any file processing failure stops the entire batch
- Detailed error messages include file context and suggested solutions
- Comprehensive validation of file formats, naming conventions, and data integrity
- Specific error reporting for Excel structure issues, missing worksheets, and data extraction failures

## API Endpoints

- `POST /upload`: File upload and processing initiation
- `GET /status`: Real-time processing progress
- `POST /reset`: Reset processing state
- `GET /files`: List uploaded files
- `POST /files/clear`: Clear uploads directory
- `GET /download/:filename`: Download processed files

## Development Notes

### Excel Processing
- Uses XLSX library for reading Excel files and handling merged cells
- Uses ExcelJS for writing to preserve original formatting when appending data
- Handles merged cell value extraction from master (top-left) cells
- Supports fuzzy matching for worksheet names and field mappings

### File Upload Configuration
- 50MB file size limit
- Only accepts .xlsx and .xls files
- Automatic timestamp-based filename collision handling
- Validates file accessibility and format before processing

### Language Mapping
The application includes hardcoded language mappings (EN>SV → sv-SE, etc.) to avoid requiring language_mapping.xlsx uploads. Update `modules/languageMapping.js` to modify these mappings.

### Asynchronous Processing
The application processes files asynchronously with real-time progress updates. The frontend polls the `/status` endpoint for progress information during processing.

## Debugging and Troubleshooting

### Common Issues
1. **File naming format errors**: Verify score card files follow exact naming convention
2. **Missing worksheets**: Check Summary_{pe_name} worksheet exists and PE name extraction is correct
3. **Data matching failures**: Verify LOB, batch, and language code matching between files
4. **Excel structure problems**: Ensure required cells exist and merged cell handling is working

### Logging
The application provides detailed console logging for:
- File processing steps and progress
- Excel data extraction details
- Data matching and calculation results
- Error diagnostics with specific cell locations and values

### Performance Considerations
- Processes files sequentially to provide clear error context
- Uses streaming for large file handling
- Implements progress tracking for long-running operations
- Memory-efficient Excel processing with proper resource cleanup