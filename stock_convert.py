import pandas as pd
from lxml import etree
import re

INPUT_FILE = "stock.xml"
OUTPUT_FILE = "stock_items.xlsx"


# ✅ Clean XML
def clean_xml_content(content):
    content = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', content)
    content = re.sub(r'&(?!amp;|lt;|gt;|quot;|apos;)', '&amp;', content)
    return content


# ✅ Parse Stock XML
def parse_stock_xml(file_path):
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

    stock_items = root.findall(".//STOCKITEM")
    print(f"🔍 Found {len(stock_items)} stock items")

    for item in stock_items:
        # Item Name
        name = item.get("NAME") or item.findtext("NAME") or ""

        # Group
        parent = item.findtext("PARENT") or ""

        # Unit
        unit = item.findtext("BASEUNITS") or ""

        # Opening Quantity
        opening_qty = item.findtext("OPENINGBALANCE") or ""

        # Rate
        rate = item.findtext("RATE") or ""

        # Opening Value
        opening_value = item.findtext("OPENINGVALUE") or ""

        # ✅ GST Rate — extract IGST rate from nested GSTDETAILS.LIST
        gst_rate = ""
        for gst_detail in item.findall(".//GSTDETAILS.LIST"):
            for rate_detail in gst_detail.findall(".//RATEDETAILS.LIST"):
                duty_head = (rate_detail.findtext("GSTRATEDUTYHEAD") or "").strip()
                if duty_head == "IGST":
                    raw = (rate_detail.findtext("GSTRATE") or "").strip()
                    if raw:
                        try:
                            gst_rate = f"GST {int(float(raw))}%"
                        except ValueError:
                            gst_rate = f"GST {raw}%"
                    break
            if gst_rate:
                break

        # ✅ HSN Code — nested inside HSNDETAILS.LIST
        hsn = item.findtext(".//HSNDETAILS.LIST/HSNCODE") or ""

        data.append({
            "Item Name": name,
            "Group": parent,
            "Unit": unit,
            "Opening Quantity": opening_qty,
            "Rate": rate,
            "Opening Value": opening_value,
            "GST %": gst_rate,
            "HSN Code": hsn
        })

    return data


# ✅ Main
def main():
    data = parse_stock_xml(INPUT_FILE)

    if not data:
        print("⚠️ No data extracted.")
        return

    print(f"📊 Extracted {len(data)} items")

    df = pd.DataFrame(data)

    print("💾 Writing Excel...")
    df.to_excel(OUTPUT_FILE, index=False)

    print(f"✅ Done! File saved as {OUTPUT_FILE}")


if __name__ == "__main__":
    main()