#!/usr/bin/env python3
"""
Invoice OCR Module using Qwen3-VL via LM Studio
Extracts invoice date, amount, and product name from PDF invoices
"""

import os
import json
import base64
from io import BytesIO
from pathlib import Path
from typing import Dict, Optional, List
from dataclasses import dataclass

from openai import OpenAI
from pdf2image import convert_from_path
from PIL import Image
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Configuration
LM_STUDIO_BASE_URL = os.getenv("LM_STUDIO_BASE_URL", "http://localhost:1234/v1")
MODEL_NAME = os.getenv("MODEL_NAME", "qwen3-vl-8b")
TEMPERATURE = float(os.getenv("TEMPERATURE", "0.1"))
MAX_TOKENS = int(os.getenv("MAX_TOKENS", "500"))


@dataclass
class InvoiceData:
    """Structured invoice data"""
    invoice_number: str
    date: str
    amount: str
    product: str
    filename: str
    success: bool = True
    error: Optional[str] = None


class InvoiceOCR:
    """OCR processor for invoices using Qwen3-VL vision model"""
    
    def __init__(self, base_url: str = LM_STUDIO_BASE_URL, model: str = MODEL_NAME):
        """Initialize OCR processor with LM Studio client"""
        self.client = OpenAI(
            base_url=base_url,
            api_key="lm-studio"  # LM Studio doesn't require real API key
        )
        self.model = model
        
    def test_connection(self) -> bool:
        """Test connection to LM Studio API"""
        try:
            models = self.client.models.list()
            print(f"✓ Connected to LM Studio")
            print(f"  Available models: {[m.id for m in models.data]}")
            return True
        except Exception as e:
            print(f"✗ Failed to connect to LM Studio: {e}")
            print(f"  Make sure LM Studio is running at {LM_STUDIO_BASE_URL}")
            return False
    
    def pdf_to_image(self, pdf_path: Path) -> Optional[Image.Image]:
        """Convert first page of PDF to PIL Image"""
        try:
            # Convert first page only (most invoices are single page)
            images = convert_from_path(pdf_path, first_page=1, last_page=1, dpi=200)
            if images:
                return images[0]
            return None
        except Exception as e:
            print(f"  ✗ Error converting PDF to image: {e}")
            return None
    
    def image_to_base64(self, image: Image.Image) -> str:
        """Convert PIL Image to base64 string"""
        buffered = BytesIO()
        # Resize if too large to reduce token usage
        max_size = 1024
        if max(image.size) > max_size:
            ratio = max_size / max(image.size)
            new_size = tuple(int(dim * ratio) for dim in image.size)
            image = image.resize(new_size, Image.Resampling.LANCZOS)
        
        image.save(buffered, format="PNG")
        return base64.b64encode(buffered.getvalue()).decode('utf-8')
    
    def extract_invoice_data(self, image: Image.Image, filename: str) -> InvoiceData:
        """Extract invoice data from image using vision model"""
        try:
            # Convert image to base64
            image_base64 = self.image_to_base64(image)
            
            # Create prompt for structured extraction
            prompt = """请从这张发票图片中提取以下信息：
1. 发票号码 (发票的唯一编号)
2. 开票日期 (格式: YYYY-MM-DD)
3. 金额总计 (只提取数字，不要货币符号，例如: 1234.56)
4. 商品或服务名称 (主要商品名称)

请以JSON格式返回结果，格式如下：
{"invoice_number": "发票号码", "date": "开票日期", "amount": "金额数字", "product": "商品名称"}

只返回JSON，不要其他解释。"""
            
            # Call vision model
            response = self.client.chat.completions.create(
                model=self.model,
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
                temperature=TEMPERATURE,
                max_tokens=MAX_TOKENS
            )
            
            # Parse response
            content = response.choices[0].message.content.strip()
            
            # Try to extract JSON from response
            # Sometimes models wrap JSON in markdown code blocks
            if "```json" in content:
                content = content.split("```json")[1].split("```")[0].strip()
            elif "```" in content:
                content = content.split("```")[1].split("```")[0].strip()
            
            # Parse JSON
            data = json.loads(content)
            
            return InvoiceData(
                invoice_number=data.get("invoice_number", "N/A"),
                date=data.get("date", "N/A"),
                amount=data.get("amount", "N/A"),
                product=data.get("product", "N/A"),
                filename=filename,
                success=True
            )
            
        except json.JSONDecodeError as e:
            print(f"  ✗ Failed to parse JSON response: {e}")
            print(f"    Raw response: {content[:200]}")
            return InvoiceData(
                invoice_number="N/A",
                date="N/A",
                amount="N/A",
                product="N/A",
                filename=filename,
                success=False,
                error=f"JSON parse error: {str(e)}"
            )
        except Exception as e:
            print(f"  ✗ Error during OCR: {e}")
            return InvoiceData(
                invoice_number="N/A",
                date="N/A",
                amount="N/A",
                product="N/A",
                filename=filename,
                success=False,
                error=str(e)
            )
    
    def process_invoice(self, pdf_path: Path) -> InvoiceData:
        """Process a single invoice PDF"""
        print(f"Processing: {pdf_path.name}")
        
        # Convert PDF to image
        image = self.pdf_to_image(pdf_path)
        if not image:
            return InvoiceData(
                invoice_number="N/A",
                date="N/A",
                amount="N/A",
                product="N/A",
                filename=pdf_path.name,
                success=False,
                error="Failed to convert PDF to image"
            )
        
        # Extract data
        return self.extract_invoice_data(image, pdf_path.name)


def test_connection():
    """Test function for LM Studio connection"""
    ocr = InvoiceOCR()
    return ocr.test_connection()


def main():
    """Test with a single invoice"""
    import sys
    
    if len(sys.argv) < 2:
        print("Usage: python3 invoice_ocr.py <pdf_file>")
        print("   or: python3 invoice_ocr.py --test-connection")
        sys.exit(1)
    
    if sys.argv[1] == "--test-connection":
        test_connection()
        sys.exit(0)
    
    pdf_path = Path(sys.argv[1])
    if not pdf_path.exists():
        print(f"Error: File not found: {pdf_path}")
        sys.exit(1)
    
    # Process invoice
    ocr = InvoiceOCR()
    result = ocr.process_invoice(pdf_path)
    
    # Print result
    print("\n" + "="*60)
    if result.success:
        print("✓ Extraction successful!")
        print(f"  Invoice#: {result.invoice_number}")
        print(f"  Date:     {result.date}")
        print(f"  Amount:   {result.amount}")
        print(f"  Product:  {result.product}")
    else:
        print("✗ Extraction failed!")
        print(f"  Error: {result.error}")
    print("="*60)


if __name__ == "__main__":
    main()
