"""Built-in pick-list choices for the report forms (the admin page can override them)."""
DEFAULT_OPTIONS = {
    "Sample / build type": ["EVT", "DVT", "PVT"],
    "Report type": ["Charging", "Discharging", "Charging & Discharging"],
    "Charger adapter": ["18 Watt", "33 Watt", "45 Watt"],
    "Charger sample type": ["DVT", "PP"],
    "SW version": [],
    "Battery": ["5000mAh", "6000mAh", "7000mAh", "10000mAh"],
    "Device info": ["3+64GB", "4+64GB", "4+128GB", "6+64GB", "6+128GB", "8+64GB", "8+128GB", "8+256GB"],
    "Connector": ["B-C", "C-C"],
}
