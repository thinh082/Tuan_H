from pptx import Presentation
from copy import deepcopy
from io import BytesIO

src=Presentation('output/cyber_resilience_zero_trust_bo_sung.pptx')
out=Presentation()
out.slide_width=src.slide_width; out.slide_height=src.slide_height
for old in src.slides:
    new=out.slides.add_slide(out.slide_layouts[6])
    for shape in old.shapes:
        elem=deepcopy(shape.element)
        if shape.shape_type == 13:
            old_id=shape._element.blipFill.blip.rEmbed
            _,new_id=new.part.get_or_add_image_part(BytesIO(shape.image.blob))
            for node in elem.iter():
                for name,value in list(node.attrib.items()):
                    if value==old_id: node.set(name,new_id)
        new.shapes._spTree.insert_element_before(elem,'p:extLst')
    if old.has_notes_slide:
        new.notes_slide.notes_text_frame.text=old.notes_slide.notes_text_frame.text
out.save('output/Zero_Trust_20_slide_moi.pptx')
print('slides:',len(out.slides))
