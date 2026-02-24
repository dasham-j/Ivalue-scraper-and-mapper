import csv
import os
import uuid
import datetime
import re

def escape_str(s):
    if not s: return ""
    return str(s).replace('\\', '\\\\').replace('"', '\\"')

def format_date(d_str):
    try:
        dt = datetime.datetime.strptime(d_str, "%B %d, %Y")
        return dt.strftime("%Y-%m-%dT%H:%M:%SZ")
    except:
        return datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

def clean_tag(s):
    if not s: return "others"
    return s.strip().lower().replace(" ", "-").replace("_", "-").replace("/", "-")

def convert_to_sharetribe_relational_edn(csv_path, edn_path):
    print(f"Reading {csv_path}...")
    
    try:
        with open(csv_path, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            rows = list(reader)
    except FileNotFoundError:
        print(f"Error: {csv_path} not found.")
        return

    print(f"Converting {len(rows)} listings to Sharetribe Relational EDN...")

    with open(edn_path, "w", encoding="utf-8") as out:
        # 1. Header
        out.write('{:ident :ivalue-dotmed-import\n :data [\n')

        # 2. Users (Vendors)
        # Find unique vendors in the dataset
        unique_vendors = []
        for row in rows:
            v_url = row.get("vendor_url", "").strip()
            if v_url and v_url not in unique_vendors:
                unique_vendors.append(v_url)
                
        # If no vendors were found (maybe old data), add a default one
        if not unique_vendors:
            unique_vendors.append("default_vendor")

        # Map vendor_url to an alias for easy lookup during listing creation
        vendor_aliases = {}
        for i, v_url in enumerate(unique_vendors, 1):
            vendor_alias = f":user/vendor_store_{i}"
            vendor_aliases[v_url] = vendor_alias
            
            created_at = '#inst "2026-01-27T14:01:57Z"'
            email = f'vendor{i}@ivalue-production.com'
            fst_name = "DotMed"
            lst_name = f"Store {i}"
            
            user_line = (
                f'[[:im.user/id {vendor_alias}] '
                f'#:im.user{{:createdAt {created_at} '
                f':primaryEmail {{:im.email/address "{email}" :im.email/verified true}} '
                f':profile {{:im.userProfile/firstName "{fst_name}" :im.userProfile/lastName "{lst_name}"}} '
                f':role [:user.role/provider]}}],\n'
            )
            out.write(user_line)

        # 3. Listings and Images
        for idx, row in enumerate(rows):
            # Assign to the correct vendor based on the URL in the CSV
            v_url = row.get("vendor_url", "").strip() or "default_vendor"
            vendor_alias = vendor_aliases.get(v_url, vendor_aliases[unique_vendors[0]])
            
            listing_uuid = str(uuid.uuid4())
            listing_alias = f":listing/dotmed-{idx}"
            
            title = escape_str(row.get("title", ""))
            desc = escape_str(row.get("description", ""))
            created_at = f'#inst "{format_date(row.get("date_listed"))}"'
            
            # Build publicData exactly mimicking the requested structure
            # e.g. :listingType "single_item" :transactionProcessAlias "default-purchase/release-1" :unitType "item" :brand ["ge-healthcare"] :condition "used" :category ["imaging"] :subCategory "ct-scanner" :shippingEnabled true :shippingPriceInSubunitsOneItem 18000
            
            b_val = clean_tag(row.get("Brand"))
            c_val = clean_tag(row.get("Category"))
            cond_val = clean_tag(row.get("Condition"))
            spec_val = clean_tag(row.get("Medical Specialties"))
            l_type = "single_item" if "Single" in row.get("Listing type", "") else "multiple_items"

            public_data_parts = [
                f':listingType "{l_type}"',
                f':transactionProcessAlias "default-purchase/release-1"',
                f':unitType "item"',
                f':brand ["{b_val}"]',
                f':condition "{cond_val}"',
                f':category ["{c_val}"]',
                f':subCategory "{spec_val}"',
                f':shippingEnabled true',
                f':shippingPriceInSubunitsOneItem 18000'
            ]
            pd_str = "{" + " ".join(public_data_parts) + "}"
            
            listing_line = (
                f'[[:im.listing/id #uuid "{listing_uuid}" {listing_alias}] '
                f'#:im.listing{{:title "{title}" :description "{desc}" :state :listing.state/published '
                f':createdAt {created_at} :author #im/ref {vendor_alias} :publicData {pd_str}}} ],\n'
            )
            out.write(listing_line)
            
            # Images
            all_images_str = row.get("all_image_urls", "")
            if all_images_str:
                image_urls = [u.strip() for u in all_images_str.split(';') if u.strip()]
            else:
                image_urls = [row.get("image_url", "")]
                
            for sort_order, img_url in enumerate(image_urls, start=1):
                if not img_url: continue
                img_uuid = str(uuid.uuid4())
                img_line = (
                    f'[[:im.image/id #uuid "{img_uuid}"] '
                    f'#:im.image{{:url "{escape_str(img_url)}" :sortOrder {sort_order} :listing #im/ref {listing_alias}}}],\n'
                )
                out.write(img_line)

        # Close the data array and Ident block
        out.write(' ]}\n')

    print(f"Done! Saved to {edn_path}")

if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_file = os.path.join(base_dir, "dotmed_listings.csv")
    edn_file = os.path.join(base_dir, "dotmed_listings.edn")
    
    convert_to_sharetribe_relational_edn(csv_file, edn_file)
