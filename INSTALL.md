# Quick Installation Guide

## For Windows Users

1. **Download and extract** the powerpoint-mcp-server package
2. **Open Command Prompt** in the extracted folder
3. **Run the setup script**:
   ```cmd
   setup.bat
   ```
4. **Configure Claude Desktop** (see below)

## For macOS/Linux Users

1. **Download and extract** the powerpoint-mcp-server package
2. **Open Terminal** in the extracted folder
3. **Make setup script executable and run**:
   ```bash
   chmod +x setup.sh
   ./setup.sh
   ```
4. **Configure Claude Desktop** (see below)

## Manual Installation

If the setup scripts don't work:

1. **Create virtual environment**:
   ```bash
   python -m venv venv
   ```

2. **Activate virtual environment**:
   - Windows: `venv\Scripts\activate`
   - macOS/Linux: `source venv/bin/activate`

3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## Claude Desktop Configuration

1. **Find your Claude Desktop config file**:
   - Windows: `%APPDATA%\Claude\claude_desktop_config.json`
   - macOS: `~/Library/Application Support/Claude/claude_desktop_config.json`

2. **Edit the config file** and add:
   ```json
   {
     "mcpServers": {
       "powerpoint-editor": {
         "command": "python",
         "args": ["C:\\full\\path\\to\\pptx_mcp_server.py", "--stdio"],
         "env": {}
       }
     }
   }
   ```

   **Important**: Replace `C:\\full\\path\\to\\` with the actual full path to where you extracted the files.

3. **Restart Claude Desktop**

## Verify Installation

1. **Test the server** (optional):
   ```bash
   python pptx_mcp_server.py
   ```
   Then run: `python examples/test_server.py`

2. **Check in Claude Desktop**: Ask Claude to "create a new PowerPoint presentation" - if it works, installation was successful!

## Troubleshooting

- **"Module not found"**: Make sure you activated the virtual environment
- **"Permission denied"**: Run as administrator or check file permissions
- **Claude Desktop not connecting**: Verify the full path in the config file

For more details, see the complete README.md file.
