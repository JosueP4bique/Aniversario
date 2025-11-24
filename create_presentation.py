from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.enum.dml import MSO_MATERIAL

# Create a presentation object
prs = Presentation()

# Slide 1: Title Slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
title.text = "What is Multimedia?"
subtitle = slide.placeholders[1]
subtitle.text = "Exploring the World of Digital Media"

# Add 3D effect to title (simulate with rotation)
title_frame = title.text_frame
title_frame.paragraphs[0].font.size = Pt(44)
title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

# Add a 3D cube shape
left = Inches(4)
top = Inches(3)
width = Inches(2)
height = Inches(2)
cube = slide.shapes.add_shape(MSO_SHAPE.CUBE, left, top, width, height)
cube.fill.solid()
cube.fill.fore_color.rgb = RGBColor(255, 0, 0)
cube.line.color.rgb = RGBColor(0, 0, 0)
cube.three_d_format.depth = Pt(20)
cube.three_d_format.rotation_x = 30
cube.three_d_format.rotation_y = 30
cube.three_d_format.material = MSO_MATERIAL.MATTE

# Slide 2: Definition
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Definition of Multimedia"
content = slide.placeholders[1].text_frame
content.text = "Multimedia is the integration of multiple forms of media, including text, audio, video, images, and interactive content, to convey information or entertainment."

# Add 3D sphere
sphere = slide.shapes.add_shape(MSO_SHAPE.SPHERE, Inches(5), Inches(2), Inches(1.5), Inches(1.5))
sphere.fill.solid()
sphere.fill.fore_color.rgb = RGBColor(0, 255, 0)
sphere.three_d_format.depth = Pt(15)
sphere.three_d_format.rotation_x = 20
sphere.three_d_format.material = MSO_MATERIAL.PLASTIC

# Slide 3: Types of Multimedia
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Types of Multimedia"
content = slide.placeholders[1].text_frame
content.text = "• Text: Written content\n• Audio: Sound and music\n• Video: Moving images\n• Images: Static visuals\n• Interactive: User engagement"

# Add 3D shapes for each type
shapes = [MSO_SHAPE.RECTANGLE, MSO_SHAPE.OVAL, MSO_SHAPE.TRIANGLE, MSO_SHAPE.PENTAGON, MSO_SHAPE.HEXAGON]
colors = [RGBColor(255, 0, 0), RGBColor(0, 255, 0), RGBColor(0, 0, 255), RGBColor(255, 255, 0), RGBColor(255, 0, 255)]
for i, (shape_type, color) in enumerate(zip(shapes, colors)):
    shape = slide.shapes.add_shape(shape_type, Inches(1 + i*1.2), Inches(4), Inches(1), Inches(1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.three_d_format.depth = Pt(10)
    shape.three_d_format.rotation_y = 15 + i*10
    shape.three_d_format.material = MSO_MATERIAL.METAL

# Slide 4: Examples and Applications
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Examples and Applications"
content = slide.placeholders[1].text_frame
content.text = "• Websites and online courses\n• Video games and animations\n• Presentations and advertising\n• Virtual reality experiences\n• Educational software"

# Add 3D pyramid
pyramid = slide.shapes.add_shape(MSO_SHAPE.PYRAMID, Inches(6), Inches(3), Inches(1.5), Inches(1.5))
pyramid.fill.solid()
pyramid.fill.fore_color.rgb = RGBColor(128, 0, 128)
pyramid.three_d_format.depth = Pt(25)
pyramid.three_d_format.rotation_x = 40
pyramid.three_d_format.material = MSO_MATERIAL.WIREFRAME

# Slide 5: Conclusion
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Conclusion"
content = slide.placeholders[1].text_frame
content.text = "Multimedia enhances communication and learning by combining various media types. With advancements in technology, the possibilities for multimedia applications continue to grow."

# Add 3D cone
cone = slide.shapes.add_shape(MSO_SHAPE.CONE, Inches(5), Inches(4), Inches(1), Inches(1.5))
cone.fill.solid()
cone.fill.fore_color.rgb = RGBColor(255, 165, 0)
cone.three_d_format.depth = Pt(18)
cone.three_d_format.rotation_y = 25
cone.three_d_format.material = MSO_MATERIAL.POWDER

# Save the presentation
prs.save('multimedia.pptx')