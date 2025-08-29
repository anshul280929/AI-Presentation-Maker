import os

import google.generativeai as genai
from dotenv import load_dotenv
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from PIL import Image
import requests
import io
import json

load_dotenv()

class PPTGenrator:
  def __init__(self,api_key=None):
    self.api_key=api_key
    if not self.api_key:
      raise ValueError("Gemini API not there")

    genai.configure(api_key=self.api_key)
    self.model=genai.GenerativeModel('gemini-2.5-pro')
    self.model_vision=genai.GenerativeModel('gemini-2.5-pro')

    self.presentation=Presentation()

  def genrate_content_outline(self,topic,num_slides=5):
    """Genrating Content Using Gemini"""
    prompt=f"""
    Create a detailed outline for a PowerPoint presentation on "{topic}" with {num_slides} slides.
    Return the response as a JSON array with the following structure:
    [
        {{
            "title": "Slide Title",
            "content": "Main content points as bullet points",
            "slide_type": "title|content|image|conclusion"
        }}
    ]

    Make sure the content is engaging, informative, and well-structured.
    The response must be a valid JSON array.
    """
    try:
      response=self.model.generate_content(prompt)
      content=response.text.strip()

      if"```json" in content:
        content=content.split("```json")[1].split("```")[0].strip()
      elif "```" in content:
        content=content.split("```")[1].split("```")
      
      if not content.startswith('[') or not content.endswith(']'):
        return None
      try:
        return json.loads(content)
      except json.JSONDecodeError as e:
        print(e)
        return None
    except Exception as e:
      print(e)
      return None

  def generate_image_description(self,slide_content):
    prompt=f"""
    Based on slide content suggest relevant image description that would enhance the presentation
    {slide_content}
    Return only a brief, descritptive phrase suitable for image search(max 5 words)
    """
    try:
      response=self.model.generate_content(prompt)
      content=response.text.strip()
      return content
    
    except Exception as e:
      print(e)
      return "Professional Presentation"

  def download_image(self,query,save_path="temp_image.jpg"):
    try:
      url="https://api.pexels.com/v1/search"
      headers={
        "Authorization":os.getenv("")
      }

      params={
        "query":query,
        "per_page":1,
        "orientation":"landscape"
      }

      response=requests.get(url,headers=headers,params=params)
      response.raise_for_status

      data=response.json()
      if not data.get('photo'):
        raise ValueError("No photos found")
      
      image_url=data['photos'][0]['src']['original']
      image_response=requests.get(image_url)
      image_response.raise_for_status()

      with open(save_path,'wb') as f:
        f.write(image_response.contnet)

      return save_path
    except Exception as e:
      print(e)
      return None

  def create_title_slide(self,title,subtitle=""):
    slide_layout=self.presentation.slide_layouts[0]
    slide=self.presentation.slides.add_slide(slide_layout)
    title_shape=slide.shapes.title
    title_shape.text=title
    title_shape.text_frame.paragraphs[0].font.size=Pt(30)
    title_shape.text_frame.paragraphs[0].font.bold=True
    title_shape.text_frame.paragraphs[0].font.color.rgb=RGBColor(0,0,0)
    title_shape.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER

    if subtitle:
      subtitle_shape=slide.placeholders[1]
      subtitle_shape.text=subtitle
      subtitle_shape.text_frame.paragraphs[0].font.size=Pt(20)
      subtitle_shape.text_frame.paragraphs[0].font.color.rgb=RGBColor(0,0,0)
      subtitle_shape.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER

  def create_content_slide(self,title,content,include_image):
    slide_layout=self.presentation.slide_layouts[1]
    slide=self.presentation.slides.add_slide(slide_layout)

    title_shape=slide.shapes.title
    title_shape.text=title
    title_shape.text_frame.paragraphs[0].font.size=Pt(30)
    title_shape.text_frame.paragraphs[0].font.bold=True
    
    content_shape=slide.placeholders[1]
    content_shape.text=content
    
    text_frame=content_shape.text_frame
    for paragraph in text_frame.paragraphs:
      paragraph.font.size=Pt(20)
      paragraph.font.color.rgb=RGBColor(0,0,0)

    if include_image:
      try:
        image_description=self.generate_image_description(content)
        image_path=self.download_image(image_description)
        if image_path and os.path.exists(image_path):
          slide.shapes.add_picture(image_path,Inches(6),Inches(2),width=Inches(4))
          os.remove(image_path)
      except Exception as e:
        print(e)
      
    return slide

  def create_image_slide(self,title,image_path):
    slide_layout=self.presentation.slide_layouts[1]
    slide=self.presentation.slides.add_slide(slide_layout)
    
    title_box=slide.shapes.add_textbox(Inches(1),Inches(1),Inches(8),Inches(1))
    title_frame=title_box.text_frame
    title_frame.text=title
    title_box.text_frame.text=title
    title_box.text_frame.paragraphs[0].font.size=Pt(30)
    title_box.text_frame.paragraphs[0].font.bold=True
    title_box.text_frame.paragraphs[0].font.color.rgb=RGBColor(0,0,0)
    title_box.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER

    content_box=slide.shapes.add_textbox(Inches(0.5),Inches(2),Inches(4),Inches(5))
    content_frame=content_box.text_frame
    content_frame.text=title

    for paragraph in content_frame.paragraphs:
      paragraph.font.size=Pt(20)
      paragraph.font.color.rgb=RGBColor(23,34,91)

    try:
      image_path=self.download_image(title)
      if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path,Inches(6),Inches(2),width=Inches(4))
        os.remove(image_path)
    except Exception as e:
      print(e)
    return slide

    def generate_presentation(self,topic,num_slides=5,output_file="presentation.pptx"):
      content_outline=self.genrate_content_outline(topic,num_slides)

      for slide_data in enumerate(content_outline):
        title=slide_data["title"]
        content=slide_data["content"]
        slide_type=slide_data["slide_type"]

        print(f"Creating Slide {i+1}")
        if i==0 or slide_type=="title":
          self.create_title_slide(title, "Created by Anshul")
        elif slide_type=="content":
          self.create_content_slide(title,content)
        elif slide_type=="image":
          image_query=self.generate_image_description(content)
          self.create_image_slide(title,content,image_query)
        else:
          include_image=(i%3==0)
          self.create_conclusion_slide(title,content,include_image)
      
      self.presentation.save(output_file)
      print(f"Presentation saved as {output_file}")

      return output_file

    print("Generation completed")
        