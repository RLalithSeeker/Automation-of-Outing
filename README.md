# Outing Automation System

An automated system for generating outing consent forms with dynamic date calculations and Windows Task Scheduler integration.

## Features

- **Dynamic Date Calculation**: Automatically calculates next Friday (leave date) and following Monday (return date)
- **Document Processing**: Updates dates in Word documents across paragraphs, tables, headers, and footers
- **Sequential Numbering**: Creates numbered output files (e.g., `[Student](1).docx`, `[Student](2).docx`)
- **Windows Automation**: Scheduled to run every Monday via Task Scheduler
- **Silent Operation**: Runs without user interaction or terminal output

## Prerequisites

- Python 3.x
- `python-docx` library
- Windows 10/11
- Microsoft Word document templates

## Installation

1. **Clone the repository:**
   ```bash
   git clone <repository-url>
   cd outing-automation
   ```

2. **Install Python dependencies:**
   ```bash
   pip install python-docx
   ```

3. **Prepare your template:**
   - Place your Word document template in the project folder
   - Ensure it contains date placeholders in DD/MM/YY and DD-MM-YYYY formats

## Usage

### Manual Execution
```bash
python Outing_changes.py
```

### Automated Execution
The system is configured to run automatically every Monday at 10:25 AM via Windows Task Scheduler.

## File Structure

```
outing-automation/
├── Outing_changes.py              # Main automation script
├── run_outing_automation.ps1      # PowerShell wrapper for Task Scheduler
├── README.md                      # This file
├── .gitignore                     # Git ignore rules
└── template.docx                  # Your Word document template
```

## Configuration

### Template Setup
- Use a Word document with date placeholders
- The script automatically detects and replaces:
  - First two DD/MM/YY dates (leave and return dates)
  - First DD-MM-YYYY date (signature date)

### Task Scheduler Setup
1. Open Task Scheduler (`taskschd.msc`)
2. Create Basic Task:
   - **Name**: "Outing Automation"
   - **Trigger**: Weekly, Monday, 10:25 AM
   - **Action**: Start a program
   - **Program**: `powershell.exe`
   - **Arguments**: `-WindowStyle Hidden -ExecutionPolicy Bypass -File "path\to\run_outing_automation.ps1"`
   - **Start in**: Project folder path

## Output

- **Base Template**: Remains unchanged (e.g., `Letter_of_Consent_format_for_outing[Student].docx`)
- **Generated Files**: Numbered sequentially (e.g., `Letter_of_Consent_format_for_outing[Student](1).docx`)

## Troubleshooting

### Task Scheduler Issues
- Ensure PowerShell execution policy allows script execution
- Check that the user account has necessary permissions
- Verify file paths are correct and accessible

### Python Issues
- Confirm `python-docx` is installed: `pip install python-docx`
- Check Python is in system PATH
- Verify template document exists and is accessible

### Date Calculation Issues
- Script calculates dates based on current date
- Leave date: Next Friday from today
- Return date: Monday following the leave date
- Signature date: Current date

## Extending for Multiple Students

### Option 1: Multiple Scripts
- Copy `Outing_changes.py` for each student
- Create separate Task Scheduler tasks
- Use different start times to avoid conflicts

### Option 2: Configuration File
- Create a student list file
- Modify script to process multiple students
- Single Task Scheduler task handles all students

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## License

This project is licensed under the MIT License - see the LICENSE file for details.

## Support

For issues and questions:
1. Check the troubleshooting section
2. Review Task Scheduler logs
3. Test manual execution first
4. Create an issue in the repository

## Version History

- **v1.0**: Initial release with basic automation
- **v1.1**: Added sequential numbering and silent operation
- **v1.2**: Enhanced date calculation and error handling
