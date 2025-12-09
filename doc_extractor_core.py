#!/usr/bin/env python3
"""
Generic Document Extractor Core
Dynamically extracts fields based on Configuration object
"""

import os
import json
import base64
from io import BytesIO
from pathlib import Path
from typing import Dict, Any, Optional

from openai import OpenAI
from pdf2image import convert_from_path
from PIL import Image

from config_manager import Config

class DocExtractorCore:
    """Core logic for extracting data from documents based on config"""
    
    def __init__(self, config: Config):
        self.config = config
        self.client = OpenAI(
            base_url=config.api_base_url,
            api_key="lm-studio"
        )
        
    def _build_prompt(self) -> str:
        """Construct system prompt dynamically from config"""
        prompt = self.config.prompt_template.strip() + "\n\n"
        prompt += "Extract the following fields:\n"
        
        field_descriptions = []
        for i, field in enumerate(self.config.fields, 1):
            prompt += f"{i}. {field.description}\n"
            field_descriptions.append(f'"{field.name}": "{field.description}"')
            
        prompt += "\nReturn JSON format:\n{"
        prompt += ", ".join(field_descriptions)
        prompt += "}"
        
        return prompt

    def pdf_to_image(self, pdf_path: Path) -> Optional[Image.Image]:
        """Convert first page of PDF to PIL Image"""
        try:
            images = convert_from_path(pdf_path, first_page=1, last_page=1, dpi=200)
            if images:
                return images[0]
            return None
        except Exception as e:
            return None
            
    def image_to_base64(self, image: Image.Image) -> str:
        """Convert PIL Image to base64 string"""
        buffered = BytesIO()
        max_size = 1024
        if max(image.size) > max_size:
            ratio = max_size / max(image.size)
            new_size = tuple(int(dim * ratio) for dim in image.size)
            image = image.resize(new_size, Image.Resampling.LANCZOS)
        
        image.save(buffered, format="PNG")
        return base64.b64encode(buffered.getvalue()).decode('utf-8')

    def process_document(self, file_path: Path) -> Dict[str, Any]:
        """Process a single document and return dictionary of extracted fields"""
        filename = file_path.name
        result = {"filename": filename, "success": False, "error": None}
        
        # Initialize all fields with None/Default
        for field in self.config.fields:
            result[field.name] = "N/A"
            
        print(f"Processing: {filename}")
        
        # Convert to image
        if file_path.suffix.lower() == '.pdf':
            image = self.pdf_to_image(file_path)
        else:
            # Assume image file
            try:
                image = Image.open(file_path)
            except:
                image = None
                
        if not image:
            result["error"] = "Failed to convert document to image"
            return result
            
        try:
            image_base64 = self.image_to_base64(image)
            prompt = self._build_prompt()
            
            response = self.client.chat.completions.create(
                model=self.config.model,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt},
                            {
                                "type": "image_url",
                                "image_url": {
                                    "url": f"data:image/png;base64,{image_base64}"
                                }
                            }
                        ]
                    }
                ],
                temperature=self.config.temperature,
                max_tokens=self.config.max_tokens
            )
            
            content = response.choices[0].message.content.strip()
            
            # Clean JSON
            if "```json" in content:
                content = content.split("```json")[1].split("```")[0].strip()
            elif "```" in content:
                content = content.split("```")[1].split("```")[0].strip()
                
            data = json.loads(content)
            
            # Map back to result
            for field in self.config.fields:
                if field.name in data:
                    result[field.name] = data[field.name]
            
            result["success"] = True
            
        except json.JSONDecodeError:
            result["error"] = "JSON parse error"
        except Exception as e:
            result["error"] = str(e)
            
        return result
