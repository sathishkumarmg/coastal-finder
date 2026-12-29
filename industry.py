"""Industry from the CIN: its 2nd and 3rd characters are the NIC-2008 division.

Correct for companies registered in recent years. Much older companies may have
a code from an earlier list, so their industry can be wrong."""
import re

NIC_2008 = {
    "01": "Agriculture and farming", "02": "Forestry and logging",
    "03": "Fishing and aquaculture", "05": "Coal mining",
    "06": "Oil and gas extraction", "07": "Metal ore mining",
    "08": "Other mining and quarrying", "09": "Mining support services",
    "10": "Food products manufacturing", "11": "Beverages manufacturing",
    "12": "Tobacco products manufacturing", "13": "Textiles manufacturing",
    "14": "Clothing manufacturing", "15": "Leather products manufacturing",
    "16": "Wood products manufacturing", "17": "Paper products manufacturing",
    "18": "Printing and media reproduction", "19": "Petroleum products manufacturing",
    "20": "Chemicals manufacturing", "21": "Pharmaceuticals manufacturing",
    "22": "Rubber and plastics manufacturing",
    "23": "Glass, cement and mineral products manufacturing",
    "24": "Basic metals manufacturing", "25": "Metal products manufacturing",
    "26": "Computers and electronics manufacturing",
    "27": "Electrical equipment manufacturing", "28": "Machinery manufacturing",
    "29": "Motor vehicles manufacturing", "30": "Other transport equipment manufacturing",
    "31": "Furniture manufacturing", "32": "Other manufacturing",
    "33": "Machinery repair and installation", "35": "Electricity and gas supply",
    "36": "Water supply", "37": "Sewerage", "38": "Waste collection and recycling",
    "39": "Waste management services", "41": "Building construction",
    "42": "Civil engineering", "43": "Specialised construction work",
    "45": "Motor vehicle sales and repair", "46": "Wholesale trade",
    "47": "Retail trade", "49": "Land transport", "50": "Water transport",
    "51": "Air transport", "52": "Warehousing and transport support",
    "53": "Postal and courier", "55": "Hotels and accommodation",
    "56": "Food and beverage services", "58": "Publishing",
    "59": "Film, video and music production", "60": "Broadcasting",
    "61": "Telecommunications", "62": "IT and software services",
    "63": "Information services", "64": "Financial services",
    "65": "Insurance and pension funding", "66": "Other financial activities",
    "68": "Real estate", "69": "Legal and accounting",
    "70": "Management consultancy", "71": "Architecture and engineering services",
    "72": "Scientific research and development", "73": "Advertising and market research",
    "74": "Other professional services", "75": "Veterinary services",
    "77": "Rental and leasing", "78": "Employment services",
    "79": "Travel agencies and tours", "80": "Security services",
    "81": "Building and landscape services", "82": "Office and business support",
    "84": "Public administration", "85": "Education", "86": "Healthcare",
    "87": "Residential care", "88": "Social work",
    "90": "Arts and entertainment", "91": "Libraries and museums",
    "92": "Gambling and betting", "93": "Sports and recreation",
    "94": "Membership organisations", "95": "Repair of computers and household goods",
    "96": "Other personal services", "97": "Household employers",
    "98": "Household production", "99": "International organisations",
}


def industry(cin):
    m = re.match(r"[LU](\d{2})\d{3}[A-Z]{2}\d{4}", str(cin).strip().upper())
    return NIC_2008.get(m[1], "") if m else ""


# ---------------------------------------------------------------- highlighting
MANUFACTURING = "Manufacturing (all types)"
_MANUFACTURING = {name for code, name in NIC_2008.items() if "10" <= code <= "33"}
CHOICES = [MANUFACTURING] + sorted(NIC_2008.values())
DEFAULT_HIGHLIGHT = ["IT and software services", "Education", MANUFACTURING]

# (marker, colour for light backgrounds and Excel, colour for the dark theme)
COLOURS = [("🟦", "D6E6FA", "1D4468"), ("🟩", "D8F0DC", "1F5235"),
           ("🟧", "FCE3C8", "6B4318"), ("🟪", "E9DCF7", "4B3269"),
           ("🟨", "FBF1BF", "5E541A"), ("🟥", "F9D9D9", "6A2C2C")]


def rank(name, chosen):
    """Place of this industry among the highlighted ones, or None. An industry
    picked by itself wins over "Manufacturing (all types)"."""
    if name in chosen:
        return chosen.index(name)
    if name in _MANUFACTURING and MANUFACTURING in chosen:
        return chosen.index(MANUFACTURING)
    return None
