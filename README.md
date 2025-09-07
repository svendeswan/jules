# Markdown to PowerPoint Presentation Generator

This script automatically generates a PowerPoint presentation from a Markdown file using a provided template.

## Setup

1.  **Install Dependencies:**
    Before running the script, you need to install the required Python libraries. Open your terminal or command prompt and run the following command:
    ```bash
    pip install -r requirements.txt
    ```

## How to Use

1.  **Prepare your Markdown file:**
    Create a `.md` file with your presentation content. The file should have a "frontmatter" section for the title and an optional subtitle, followed by your bullet points. See `beispiel.md` for an example.

    **Format:**
    ```markdown
    ---
    title: "Your Presentation Title"
    subtitle: "Your Optional Subtitle"
    ---
    * First bullet point.
    * Second bullet point.
    * ...and so on.
    ```

2.  **Run the script:**
    Execute the script from your terminal:
    ```bash
    python create_presentation.py
    ```

3.  **Enter the file path:**
    The script will prompt you to enter the path to your Markdown file. Type the name of your file (e.g., `beispiel.md`) and press Enter.

4.  **Find your presentation:**
    A new PowerPoint file named `presentation.pptx` will be created in the same directory.

## Customization

*   **Template:** The script uses `folienmaster.pptx` as the template. You can replace this file with your own PowerPoint template, but ensure it has appropriate layouts for a title slide and a content slide. The script assumes the first layout is for the title and the second is for content.
