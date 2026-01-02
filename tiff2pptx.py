

from pptx import Presentation
from pathlib import Path


def tiff2pptx(input_dir, output_filename):

  prs = Presentation()

  directory_path = Path(input_dir) 
  for file_path in directory_path.iterdir():

    slide_layout = prs.slide_layouts[7]
    slide = prs.slides.add_slide(slide_layout)

    pic = slide.shapes.add_picture(
      str(file_path),  # Path to image file
      left=0,                 # X position (top-left corner)
      top=0,                  # Y position (top-left corner)
      width=prs.slide_width,      # Full slide width
      height=prs.slide_height     # Full slide height
    )

  prs.save(output_filename)


if __name__ == "__main__":

  import argparse

  parser = argparse.ArgumentParser(
    description="Takes TIFFs and saves them as PPTX slide backgrounds"
  )

  parser.add_argument("-i","--input")
  parser.add_argument("-o","--output")

  args = parser.parse_args(
  )
  tiff2pptx(
    input_dir=args.input,
    output_filename=args.output
  )










