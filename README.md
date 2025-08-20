# Document Transformer for Bhagavad Gita Transcripts

An automated Python script that transforms raw transcript documents (.docx) into beautifully formatted, article-style documents while preserving original content structure, italics, and Sanskrit verses (slokas).

## 🎯 Features

- **Smart Content Extraction**: Automatically detects and extracts content from table columns (SubTs) or document body
- **Sloka Preservation**: Identifies Sanskrit verses and formats them as separate paragraphs
- **Italics Preservation**: Maintains all original italic formatting throughout the transformation
- **Content Organization**: Groups prose into readable paragraphs (4-5 sentences each) while maintaining original order
- **Template Styling**: Uses a reference document (`desired.docx`) for consistent formatting
- **Chapter Management**: Adds chapter and episode headers to each transformed document
- **Generic Structure**: Works with any chapter folder (Chapter 1, 2, 3, etc.)
- **Summary Reports**: Generates comprehensive transformation reports with statistics

## 📋 Prerequisites

- Python 3.6 or higher
- Required Python packages:
  ```bash
  pip install python-docx
  ```

## 📁 Project Structure

```
Your Project Folder/
├── main.py                          # Main transformation script
├── desired.docx                     # Template document for styling reference
├── Chapter X Transcripts Copy/      # Source folder containing raw transcripts
│   ├── HH - BG - 01 - *.docx       # Individual episode files
│   ├── HH - BG - 02 - *.docx
│   └── ...
└── transformations - Chapter X/     # Auto-generated output folder
    ├── HH - BG - 01 - *.docx       # Transformed documents
    ├── HH - BG - 02 - *.docx
    └── Summary Report - Chapter X.docx
```

## 🚀 Quick Start

1. **Clone the repository**:
   ```bash
   git clone <your-repo-url>
   cd document-transformer
   ```

2. **Install dependencies**:
   ```bash
   pip install python-docx
   ```

3. **Prepare your files**:
   - Place your `desired.docx` template in the project root
   - Create a source folder named `Chapter X Transcripts Copy` (where X is your chapter number)
   - Add your transcript .docx files to the source folder

4. **Run the script**:
   ```bash
   python main.py
   ```

5. **Check results**:
   - Transformed documents will be in `transformations - Chapter X/`
   - Review the generated summary report

## 📖 Detailed Usage Guide

### Input Document Requirements

Your source documents should contain either:

1. **Table Structure**: A table with a column containing transcript content. The script automatically detects various column names:
   - `SubTs` (original)
   - `Subtitles` / `Subtitle`
   - `Sub_Titles` / `Sub_Title`
   - `SubTsColumn`
   - `Transcript` / `Transcripts`
   - `Content`
   - `Text`
   - `Main`
   - `Body`
   
   **Note**: Column names are case-insensitive and whitespace-insensitive, so variations like "SUBTITLES", "sub titles", etc. will all be detected.

2. **Direct Content**: Content directly pasted in the document body (fallback option)

### Content Processing Rules

The script follows these transformation rules:

- **Slokas (Sanskrit Verses)**: 
  - Detected by delimiters (`||`, `॥`) or high colon density in transliterated Sanskrit
  - Each sloka becomes its own paragraph
  - Original formatting preserved

- **Prose Content**:
  - Grouped into meaningful paragraphs (maximum 4-5 sentences each)
  - Maintains sentence integrity (no mid-sentence breaks)
  - Adds proper spacing between paragraphs

- **Special Elements**:
  - Preserves all italic formatting
  - Maintains exact content order from source
  - Adds closing salutation "Jai Sri:manna:ra:yana!" at the end
  - Includes chapter/episode headers

### File Naming Convention

Input files should follow this pattern:
```
HH - BG - [Episode Number] - [Date/Description] - [Status].docx
```

Examples:
- `HH - BG - 01 - 210709 - ready for video - different format.docx`
- `HH - BG - 15 - 210717 - ready for video.docx`

### Template Document (`desired.docx`)

The template document should:
- Contain the desired paragraph styles and formatting
- Be placed in the project root directory
- Have its content cleared (the script will use only its styles)

## 🔧 Configuration Options

### Chapter Management

The script automatically detects chapter folders containing "Transcripts" in the name:
- `Chapter 1 Transcripts Copy` → `transformations - Chapter 1`
- `Chapter 2 Transcripts Copy` → `transformations - Chapter 2`
- And so on...

### Content Detection Settings

You can modify these parameters in the `is_sloka_content()` function:
- **Colon threshold**: Minimum number of colons for sloka detection (default: 3)
- **Colon percentage**: Minimum percentage of words with colons (default: 30%)
- **Paragraph limit**: Maximum prose paragraphs per document (default: 5)

## 📊 Output

### Transformed Documents
Each output document contains:
1. **Header**: `Chapter X - Episode Y` (bold, 16pt)
2. **Content**: Organized slokas and prose paragraphs
3. **Spacing**: Professional spacing between sections
4. **Closing**: Standardized salutation

### Summary Report
Generated as `Summary Report - Chapter X.docx` containing:
- Episode numbers processed
- Transformation success rate (always 100%)
- Professional table format

## 🐛 Troubleshooting

### Common Issues

1. **"Import 'docx' could not be resolved"**
   ```bash
   pip install python-docx
   ```

2. **"No Transcripts folder found"**
   - Ensure your source folder name contains "Transcripts"
   - Check folder permissions

3. **"desired.docx not found"**
   - Place the template file in the project root
   - Verify file name is exactly `desired.docx`

4. **Content appears jumbled**
   - The script preserves exact source order
   - Check source document structure
   - Verify table column naming (supports multiple variations like "SubTs", "Subtitles", "Transcript", etc.)
   - Check console output for detected column names

### Debug Mode

For troubleshooting, the script provides detailed console output:
- Source and output paths
- Files found and processed
- Paragraph extraction counts
- Episode numbers detected

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## 📝 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- Built for transforming Bhagavad Gita transcript documents
- Designed to preserve the sacred nature of Sanskrit verses
- Optimized for educational and spiritual content formatting

## 📞 Support

For questions, issues, or suggestions:
- Open an issue on GitHub
- Check the troubleshooting section above
- Review the console output for debugging information

---

**Note**: This tool is specifically designed for Bhagavad Gita transcript processing but can be adapted for similar document transformation needs with structured content containing verses and prose.

**Important**: There are known inconsistencies in **Chapter 1, Episode 15** and **Chapter 1, Episode 23** where the transcript files have different table structures compared to other episodes. 

**Technical Issue**: In these episodes, the **Subtitles table is split across multiple tables** instead of being contained in a single table. The current script only extracts content from the first subtitle table it encounters, missing content from subsequent split tables.

**Current State**: The script processes only one subtitle table per document, leading to incomplete content extraction for episodes with split table structures.

**Future Modifications Required**: To handle split subtitle tables, the code would need modification to:
1. **Detect split subtitle tables** across multiple table structures
2. **Aggregate content** from all subtitle-related tables
3. **Maintain proper ordering** of content from different table segments
4. **Avoid metadata contamination** from information tables

**Note**: Previous attempts to modify the code for split tables resulted in unwanted extraction of metadata from date/information tables. Future versions should implement more sophisticated table detection logic.

If you encounter similar discrepancies in transformations for later chapters, consider:
- **Manual processing** of problematic files
- **Modifying the transcript files** to consolidate split tables into single subtitle tables
- **Re-running the script** after structural fixes
- **Code modification** with careful consideration of table detection logic

This ensures consistent quality across all transformed documents.