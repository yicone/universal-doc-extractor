import yaml
from pathlib import Path
from typing import Dict, Any, List, Optional
from dataclasses import dataclass

@dataclass
class FieldConfig:
    name: str
    description: str
    type: str
    column_header: str
    width: int = 20
    primary_key: bool = False
    sum_in_footer: bool = False

@dataclass
class Config:
    api_base_url: str
    model: str
    temperature: float
    max_tokens: int
    prompt_template: str
    fields: List[FieldConfig]
    source_dir: Path
    output_file: Path
    sheet_name: str
    sort_by: Optional[str]
    sort_order: str
    extra_columns: List[Dict[str, Any]]

class ConfigManager:
    """Manages loading and validation of configuration files"""
    
    @staticmethod
    def load_config(config_path: str) -> Config:
        path = Path(config_path)
        if not path.exists():
            raise FileNotFoundError(f"Configuration file not found: {config_path}")
            
        with open(path, 'r', encoding='utf-8') as f:
            data = yaml.safe_load(f)
            
        system = data.get('system', {})
        extraction = data.get('extraction', {})
        output = data.get('output', {})
        
        # Parse fields
        fields = []
        for f in extraction.get('fields', []):
            fields.append(FieldConfig(
                name=f['name'],
                description=f['description'],
                type=f.get('type', 'string'),
                column_header=f.get('column_header', f['name']),
                width=f.get('width', 20),
                primary_key=f.get('primary_key', False),
                sum_in_footer=f.get('sum_in_footer', False)
            ))
            
        return Config(
            api_base_url=system.get('api_base_url', "http://localhost:1234/v1"),
            model=system.get('model', "qwen/qwen3-vl-8b"),
            temperature=system.get('temperature', 0.1),
            max_tokens=system.get('max_tokens', 500),
            prompt_template=extraction.get('prompt_template', ""),
            fields=fields,
            source_dir=Path(output.get('source_dir', 'invoices')),
            output_file=Path(output.get('output_file', 'output.xlsx')),
            sheet_name=output.get('sheet_name', 'Data'),
            sort_by=output.get('sort_by'),
            sort_order=output.get('sort_order', 'asc'),
            extra_columns=output.get('extra_columns', [])
        )

# Test loading
if __name__ == "__main__":
    try:
        config = ConfigManager.load_config("invoices.yaml")
        print(f"Loaded config for model: {config.model}")
        print(f"Fields: {[f.name for f in config.fields]}")
    except Exception as e:
        print(f"Error loading config: {e}")
