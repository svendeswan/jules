import os
import frontmatter
from pptx import Presentation
from pptx.util import Inches

def create_presentation_from_markdown(md_path, template_path, output_path):
    """
    Erstellt eine PowerPoint-Präsentation aus einer Markdown-Datei.

    Args:
        md_path (str): Der Pfad zur Markdown-Eingabedatei.
        template_path (str): Der Pfad zur PowerPoint-Vorlagendatei.
        output_path (str): Der Pfad zum Speichern der erstellten Präsentation.
    """
    if not os.path.exists(md_path):
        print(f"Fehler: Die Datei '{md_path}' wurde nicht gefunden.")
        return

    if not os.path.exists(template_path):
        print(f"Fehler: Die Vorlagendatei '{template_path}' wurde nicht gefunden.")
        return

    # Lädt die Markdown-Datei und verarbeitet den Frontmatter-Teil
    try:
        with open(md_path, 'r', encoding='utf-8') as f:
            post = frontmatter.load(f)
    except Exception as e:
        print(f"Fehler beim Lesen oder Verarbeiten der Markdown-Datei: {e}")
        return

    title = post.metadata.get('title', 'Präsentation ohne Titel')

    # Erstellt ein Präsentationsobjekt
    prs = Presentation(template_path)

    # Fügt eine Titelfolie hinzu (Annahme: Layout 0 ist die Titelfolie)
    # Es wird versucht, ein passendes Layout zu finden
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)

    # Titel und Untertitel setzen
    try:
        slide.shapes.title.text = title
        if 'subtitle' in post.metadata and len(slide.placeholders) > 1:
            slide.placeholders[1].text = post.metadata['subtitle']
    except AttributeError:
        print("Warnung: Konnte Titel oder Untertitel auf der Titelfolie nicht setzen. Überprüfen Sie das Master-Layout.")


    # Teilt den Inhalt in Aufzählungspunkte auf
    bullet_points = [line.strip()[2:] for line in post.content.split('\n') if line.strip().startswith(('* ', '- '))]

    if not bullet_points:
        print("Keine Aufzählungspunkte im Markdown-Inhalt gefunden.")
    else:
        # Fügt Inhaltsfolien hinzu (Annahme: Layout 1 ist die Inhaltsfolie)
        content_slide_layout = prs.slide_layouts[1]
        slide = None

        for point in bullet_points:
            # Wenn die Folie neu ist oder voll ist, eine neue erstellen
            if slide is None or len(slide.shapes.placeholders[1].text_frame.paragraphs) >= 7:
                slide = prs.slides.add_slide(content_slide_layout)
                # Optional: Titel für Inhaltsfolien setzen, falls im Master vorgesehen
                try:
                    slide.shapes.title.text = title
                except AttributeError:
                    # Kein Titel-Platzhalter auf dieser Folie
                    pass
                body_shape = slide.placeholders[1]
                tf = body_shape.text_frame
                tf.clear() # Bestehenden Text löschen

            p = tf.add_paragraph()
            p.text = point
            p.level = 0

    prs.save(output_path)
    print(f"Präsentation '{output_path}' wurde erfolgreich erstellt.")

if __name__ == '__main__':
    md_file_path = input("Bitte geben Sie den Pfad zur Markdown-Datei an (z.B. beispiel.md): ")
    template_file = 'folienmaster.pptx'
    output_file = 'presentation.pptx'
    create_presentation_from_markdown(md_file_path, template_file, output_file)
