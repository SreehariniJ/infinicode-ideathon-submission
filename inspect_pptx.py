import pptx
prs = pptx.Presentation(r'C:\Users\Sreeharini\OneDrive\Documents\Ideathon\[IDEATHON] Track 1 Submission Template.pptx')
for i, slide in enumerate(prs.slides):
    print(f"\n--- Slide {i+1} ---")
    for shape in slide.shapes:
        if shape.has_text_frame:
            print(f"Shape: {shape.name} | Text: {shape.text.replace(chr(10), ' ').replace(chr(11), ' ')[:100]}")
