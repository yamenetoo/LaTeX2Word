"""Optional appearance-only Word facsimile. Not for similarity checking."""
import argparse, io
import fitz
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def main():
    a=argparse.ArgumentParser();a.add_argument('pdf');a.add_argument('-o','--output',required=True);a.add_argument('--dpi',type=int,default=144);args=a.parse_args()
    pdf=fitz.open(args.pdf);doc=Document();s=doc.sections[0];s.page_width=Pt(pdf[0].rect.width);s.page_height=Pt(pdf[0].rect.height)
    s.top_margin=s.bottom_margin=s.left_margin=s.right_margin=Pt(0)
    s.header_distance=s.footer_distance=Pt(0)
    for i,page in enumerate(pdf):
        if i%25==0:print(f'Page {i+1}/{len(pdf)}',flush=True)
        im=page.get_pixmap(dpi=args.dpi,alpha=False)
        buf=io.BytesIO(im.tobytes('jpeg',jpg_quality=95))
        p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        f=p.paragraph_format;f.space_before=f.space_after=Pt(0);f.line_spacing=Pt(page.rect.height-1);f.page_break_before=i>0;f.keep_with_next=False;f.keep_together=False
        p.add_run().add_picture(buf,width=Pt(page.rect.width-1),height=Pt(page.rect.height-1))
    doc.save(args.output)
if __name__=='__main__':main()
