import pandas as pd
from lxml import etree
import re

INPUT_FILE = "ledger.xml"
OUTPUT_FILE = "ledgers.xlsx"


# ✅ Clean XML (fix invalid characters)
def clean_xml_content(content):
    content = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', content)
    content = re.sub(r'&(?!amp;|lt;|gt;|quot;|apos;)', '&amp;', content)
    return content


# ✅ Extract City, Pincode, Phone and return cleaned address
def extract_details(address):
    city = ""
    pincode = ""
    phone = ""
    cleaned = address

    # Extract phone numbers (10 digit) and remove from address
    phone_match = re.findall(r'\b\d{10}\b', cleaned)
    if phone_match:
        phone = ",".join(phone_match)
        for p in phone_match:
            cleaned = re.sub(r'[,\s]*\bPh[:\s]*' + p, '', cleaned, flags=re.IGNORECASE)
            cleaned = re.sub(r'[,\s]*' + p, '', cleaned)

    # Extract pincode (6 digit) and remove from address
    pincode_match = re.search(r'\b\d{6}\b', cleaned)
    if pincode_match:
        pincode = pincode_match.group()
        cleaned = re.sub(r'[-\s]*\b' + pincode + r'\b', '', cleaned)

    # Extract city before pincode (from original address)
    city_match = re.search(r'([A-Za-z\s]+)[-\s]*\d{6}', address)
    if city_match:
        city = city_match.group(1).strip()

    # Clean up leftover separators/whitespace
    cleaned = re.sub(r',\s*,', ',', cleaned)
    cleaned = re.sub(r'\s{2,}', ' ', cleaned)
    cleaned = cleaned.strip(' ,')

    return city, pincode, phone, cleaned


# ✅ Parse XML
def parse_tally_xml(file_path):
    print("📂 Reading XML...")

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        content = f.read()

    print("🧹 Cleaning XML...")
    content = clean_xml_content(content)

    print("🔧 Parsing XML...")
    parser = etree.XMLParser(recover=True)
    root = etree.fromstring(content.encode(), parser=parser)

    if root is None:
        print("❌ XML parsing failed!")
        return []

    data = []

    ledgers = root.findall(".//LEDGER")
    print(f"🔍 Found {len(ledgers)} ledgers")

    for ledger in ledgers:
        # Ledger Name
        name = ledger.get("NAME") or (ledger.findtext("NAME") or "")

        # Group
        parent = ledger.findtext("PARENT") or ""

        # Opening Balance
        opening = ledger.findtext("OPENINGBALANCE") or ""
        if opening:
            opening = opening.replace(" Dr", "").replace(" Cr", "").strip()

        # Address
        address_nodes = ledger.findall(".//ADDRESS") or ledger.findall(".//ADDRESS.LIST/ADDRESS")
        address = ", ".join([
            addr.text.strip() for addr in address_nodes
            if addr is not None and addr.text
        ])

        # GST Number
        gst = (
            ledger.findtext("GSTIN") or
            ledger.findtext("PARTYGSTIN") or
            ledger.findtext("GSTREGISTRATIONNUMBER") or
            ""
        )

        # State
        state = (
            ledger.findtext("LEDSTATENAME") or
            ledger.findtext("OLDLEDSTATENAME") or
            ""
        )

        # 🔥 Extract structured data
        city, pincode, phone, address = extract_details(address)

        data.append({
            "Ledger Name": name,
            "Group": parent,
            "Opening Balance": opening,
            "Address": address,
            "City": city,
            "Pincode": pincode,
            "Phone": phone,
            "State": state,
            "GST Number": gst
        })

    return data


# ✅ Main function
def main():
    data = parse_tally_xml(INPUT_FILE)

    if not data:
        print("⚠️ No data extracted.")
        return

    print(f"📊 Extracted {len(data)} ledgers")

    df = pd.DataFrame(data)

    print("💾 Writing Excel...")
    df.to_excel(OUTPUT_FILE, index=False)

    print(f"✅ Done! File saved as {OUTPUT_FILE}")


if __name__ == "__main__":
    main()