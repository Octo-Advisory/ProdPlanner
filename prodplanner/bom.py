import frappe
import pandas as pd
import io
import numpy as np
import json
import time
from frappe.utils import cstr
import math

@frappe.whitelist(allow_guest=True)
def bom(doc, fieldname, parent_name):
    """Reads an Excel file from the public directory and creates child records in BOM Upload Doctype."""
    try:
        if isinstance(doc, str):
            doc = json.loads(doc)

        if doc.get("bom_proccesed"):
            return {"status": "error", "message": "BOM already processed"}

        file_url = doc.get(fieldname)
        if not file_url:
            return {"status": "error", "message": "No file attached in field"}

        file_doc = frappe.get_doc("File", {"file_url": file_url})
        file_path = file_doc.get_full_path()

        with open(file_path, "rb") as f:
            df = pd.read_excel(io.BytesIO(f.read()), engine='openpyxl')

        original_columns = df.columns.str.strip()
        df.columns = original_columns.str.lower()

        # Mapping from lowercase to original column names
        column_map = dict(zip(df.columns, original_columns))

        if df.empty or df.isna().all().all():
            return {"status": "error", "message": "Data is not available in the uploaded file", "error_type": "data"}

        df = df.replace({np.nan: "", None: ""})

        required_columns = {"item", "size", "width", "length", "thk", "parent", "qty", "drawing no", "rm code", "rm category"}
        missing_columns = required_columns - set(df.columns)

        if missing_columns:
            return {"status": "error", "message": f"Missing required columns: {', '.join(missing_columns)}. Upload a proper file.", "error_type": "validation"}

        # Convert QTY to numeric, treating invalid values as 0
        df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0).astype(float).replace(0, 1)

        # Standardize ITEM, SIZE, and PARENT columns
        df["item"] = df["item"].astype(str).str.strip().str.upper()
        df["size"] = df["size"].astype(str).str.strip().str.upper()
        df["parent"] = df["parent"].astype(str).str.strip().str.upper()

        # Generate unique ITEM_ID
        df["item_id"] = df.apply(
            lambda row: f"{row['item']} {row['size']}" if row['size'].strip() != "" else row['item'],
            axis=1
        )

        # Preserve original row order
        df["original_index"] = range(len(df))

        grouped_data = []
        grouped = df.groupby("item_id")

        for item_id, group in grouped:
            has_parent_item = group["parent"].astype(bool).any()  # Check if any row has a parent

            if has_parent_item:
                group["merged_flag"] = 0
                grouped_data.append(group)
            else:
                if len(group) > 1:  # Ensure merging only happens when duplicates exist
                    merged_row = group.iloc[0].copy()
                    merged_row["qty"] = group["qty"].sum()
                    merged_row["merged_flag"] = 1
                    grouped_data.append(pd.DataFrame([merged_row]))
                else:
                    group["merged_flag"] = 0
                    grouped_data.append(group)

        # Reconstruct dataframe
        df = pd.concat(grouped_data).sort_values("original_index").drop(columns=["original_index"]).reset_index(drop=True)

        # Process Data for BOM Upload
        parent_doc = frappe.get_doc("BOM Upload", parent_name)
        data = df.to_dict(orient="records")

        # Identify all unique parents in the dataset
        all_parent_items = set(df["parent"].dropna().unique())

        # Orphan = Not a parent AND has no parent
        orphan_items = df[(df["parent"] == "")]

        orphan_item_ids = set(orphan_items["item_id"].unique())
        time.sleep(1)
        for row in data:
            item_value = row.get("item", "").strip()
            size_value = row.get("size", "").strip()

            if not item_value:
                continue

            if size_value:
                item_id = f"{item_value} {size_value}"
            else:
                item_id = item_value

            item_exist = frappe.db.get_value("Item", {"item_name": item_id}, "name") or ""


            def format_dimension(value):
                if isinstance(value, float) and value.is_integer():
                    return str(int(value))
                return str(value)

            width = format_dimension(row.get("width", ""))
            length = format_dimension(row.get("length", ""))
            thk = format_dimension(row.get("thk", ""))
            qty = row.get("qty", 1)

            raw_material_code = row.get("rm code", "")
            raw_material_category = row.get("rm category", "")

            is_parent_item = item_id in all_parent_items

            if is_parent_item:
                raw_material_id = ""
            else:
                if not raw_material_code:
                    raw_material_code = frappe.db.get_value("BOM Item To Raw Material Type Mapping",item_id,"raw_material_code") or ""

                if frappe.db.exists("Item", raw_material_code):
                    raw_material_id = raw_material_code
                else:
                    raw_material_id = ""

            sheet_count = ""
            pipe_count = ""

            nos = 1
            weight_per_unit  = 0

            def safe_float(val):
                try:
                    return float(val) if val else 0
                except ValueError:
                    return 0

            if raw_material_id:
                width = safe_float(width)
                length = safe_float(length)
                thk = safe_float(thk)
                qty = safe_float(qty)

                if raw_material_category.lower() == 'c':
                    nos = (float(width) * float(length) * float(thk) * float(qty) * 7.85) / 1000000

                elif raw_material_category.lower() == 'w':
                    nos = (float(width) / 305) * (float(length) / 305) * float(qty)

                elif raw_material_category.lower() == 's':
                    weight_per_unit = frappe.db.get_value("Item", raw_material_id, "weight_per_unit") or 0
                    if weight_per_unit:  # Only calculate if weight_per_unit is not zero
                        sheet_count = ((float(width) * float(length) * float(thk) * float(qty) * 7.85) / 1000000) / weight_per_unit
                        # Round sheet_count up to the nearest 0.5
                        sheet_count = math.ceil(sheet_count * 2) / 2
                        # nos = sheet_count * weight_per_unit
                        nos = (float(width) * float(length) * float(thk) * float(qty) * 7.85) / 1000000

                elif raw_material_category.lower() == 'p':
                    weight_per_unit = frappe.db.get_value("Item", raw_material_id, "weight_per_unit") or 0
                    if weight_per_unit:  # Only calculate if weight_per_unit is not zero
                        frappe.log_error(f"length {length} qty {qty}")
                        if length > 0:
                            divisor = math.floor(6000 / length)
                            if divisor < 1:
                                divisor = 1
                            pipe_count = math.ceil(qty / divisor)
                        length_m = length / 1000
                        # nos = pipe_count * weight_per_unit * 6
                        nos = length_m * float(qty) * weight_per_unit
                else:
                    nos = 1

            operation_fields = []
            if frappe.db.exists("Raw Item to Operation Mappinng", item_value):
                operation_master = frappe.get_doc("Raw Item to Operation Mappinng", item_value)
                operation_fields = [
                    value.lower() for field, value in operation_master.as_dict().items()
                    if field.startswith("operation_") and value
                ]
            else:
                operation_fields = ["cutting", "bending", "punching", "fabrication", "powder_coating","forming"]

            child_entry = {
                "item_id": item_id,
                "item": item_value,
                "original_item": item_exist,
                "parent_item": row.get("parent", "").strip(),
                "item_size": size_value,
                "item_quantity": row.get("qty", 1),
                "raw_material_id": raw_material_code,
                "raw_material_type": raw_material_category,
                "width": width,
                "length": length,
                "thickness": thk,
                "nos": nos,
                "sheet_qty" : sheet_count,
                "pipe_qty" : pipe_count,
                "drawing_no": row.get("drawing no", "").strip(),
                "item_exist": 1 if item_exist else 0,
                "raw_material_exists": 1 if raw_material_id else 0,
                "raw_material": raw_material_id if raw_material_id else '',
                "merged_flag": row.get("merged_flag", 0),
                "is_orphan": 1 if item_id in orphan_item_ids else 0,
                "wpu" : weight_per_unit
            }

            for operation in operation_fields:
                child_entry[operation] = 1

            parent_doc.append("bom_item_list", child_entry)

        parent_doc.custom_bom_file_procced = 1
        time.sleep(1)
        parent_doc.save()
        frappe.db.commit()

        response = {"status": "success", "message": "BOM processed successfully","missing_parents":[],"missing_parent_child":[]}

        # Check for missing parent items after data is added
        existing_item_ids = set(df["item_id"].dropna().astype(str).str.strip())
        parent_ids = set(df["parent"].dropna().astype(str).str.strip())

        # Remove any blank/empty parent IDs and compute the missing ones
        missing_parents = sorted(p for p in parent_ids - existing_item_ids if p.strip())

        # Create list of affected parent-child relationships
        missing_parent_relations = []

        if missing_parents:
            for row in data:
                parent_item = row.get("parent", "").strip()
                child_item = row.get("item", "").strip()
                if parent_item in missing_parents:
                     missing_parent_relations.append({
                        "parent": parent_item,
                        "child": child_item
                    })

            response =  {
                "status": "success",
                "message": "Some parent items are not found in BOM items. Please review before submission.",
                "missing_parents": missing_parents,
                "missing_parent_child": missing_parent_relations,
            }
        time.sleep(1)
        parent_doc.response = response
        parent_doc.save()
        frappe.db.commit()
        return response

    except Exception as e:
        frappe.log_error(f"Error in BOM processing: {str(e)}")
        return {"status": "error", "message": f"Unexpected error: {str(e)}", "error_type": "exception"}

@frappe.whitelist(allow_guest=True)
def create_bom_item(doc):
    try:
        if isinstance(doc, str):
            doc = frappe.parse_json(doc)

        bom_items = doc.get("bom_item_list")
        if not isinstance(bom_items, list):
            frappe.throw("Invalid BOM data format")

        total_items = len(bom_items)
        completed_items = 0

        frappe.publish_realtime("creating_item", {"message": "Creating Items...", "progress": 0}, user=frappe.session.user)

        for item in bom_items:
            item_id = cstr(item.get('item_id')).strip()

            # One question: does the item exist? get_value returns the NAME (e.g. SFG00006204), not 1.
            item_name = frappe.db.get_value("Item", {"item_name": item_id}, "name")

            # Create only if truly missing
            if not item_name:
                new_item = frappe.get_doc({
                    "doctype": "Item",
                    "item_name": item_id,
                    "item_group": "FG" if item.get("is_orphan") else "SFG",
                    "naming_series": "FG.########" if item.get("is_orphan") else "SFG.########",
                    "valuation_rate": 0.01,
                    "custom_auto_created": 1,
                    "gst_hsn_code": 94032010
                })
                new_item.insert(ignore_permissions=True, ignore_if_duplicate=True)
                item_name = new_item.name

            # Always stamp this row (fills blanks, skips rows already correct)
            if item.get("original_item") != item_name:
                frappe.db.set_value("BOM Upload Table", item.get("name"), {
                    "original_item": item_name,
                    "item_exist": 1
                })

            completed_items += 1
            progress = int((completed_items / total_items) * 100)
            frappe.publish_realtime("creating_item", {"message": f"Processing {completed_items}/{total_items} Items", "progress": progress}, user=frappe.session.user)

        frappe.db.commit()  # single commit after the loop — faster than committing per row

        frappe.publish_realtime("creating_item", {"message": "Items created successfully!", "progress": 100}, user=frappe.session.user)
        frappe.db.set_value("BOM Upload", doc.name, "custom_bom_item_created", 1)
        frappe.db.commit()
        time.sleep(3)

        return {"status": "success", "message": "BOM items processed successfully"}
    except Exception as e:
        frappe.throw(f"Exception: {e}")

@frappe.whitelist(allow_guest=True)
def create_bom(doc):
    try:
        if isinstance(doc, str):
            doc = frappe.parse_json(doc)

        bom_items = doc.get("bom_item_list")
        if not isinstance(bom_items, list):
            frappe.throw("Invalid BOM data format")

        total_boms = len(bom_items)
        completed_boms = 0

        parent_items = set(
            item.get("parent_item")
            for item in bom_items
            if item.get("parent_item")
        )

        frappe.publish_realtime("bom_progress", {"message": "Creating BOMs...", "progress": 0},user=frappe.session.user)

        operation_fields = {
            "cutting": "Cutting",
            "bending": "Bending",
            "punching": "Punching",
            "fabrication": "Fabrication",
            "powder_coating": "Powder Coating",
            "forming": "Forming"
        }

        # Step 1: Create BOMs for child (non-parent) items
        for item in bom_items:
            main_item_id = item.get('item_id')
            if main_item_id not in parent_items:
                # main_item_id = item.get('item_id')
                item_id = frappe.get_value("Item", {"item_name": main_item_id}, "name")
                item_qty = item.get('item_quantity') or 1
                nos = item.get('nos') or 1
                raw_material = item.get('raw_material')

                required_operations = [
				    name for key, name in operation_fields.items() if item.get(key)
				] or list(operation_fields.values())

                # Check for existing BOM
                components = [{"item_code": raw_material, "qty": float(nos)}]
                existing_bom_name = find_matching_bom(item_id, components, float(item_qty), required_operations)

                if existing_bom_name:
                    frappe.db.set_value("BOM Upload Table", item.get("name"), "bom_id", existing_bom_name)
                    continue

                # Create new BOM
                new_bom = frappe.get_doc({
                    "doctype": "BOM",
                    "item": item_id,
                    "quantity": float(item_qty),
                    "company": "Effistack India Private Limited",
                    "with_operations": 1,
                    "items": [],
                    "operations": []
                })
                raw_type = item.get("raw_material_type", "").lower()
                custom_qty = {
                    's': item.get("sheet_qty"),
                    'p': item.get("pipe_qty")
                }.get(raw_type)

                # Determine the label for sheet or pipe
                unit_label = {
                    's': 'sheet',
                    'p': 'pipe'
                }.get(raw_type, '')

                # Combine qty with label
                custom_qty_with_unit = f"{custom_qty} {unit_label}" if custom_qty is not None else ""
                frappe.log_error("raw type is", raw_type)
                new_bom.append("items", {
                    "do_not_explode" : 1,
                    "item_code": raw_material,
                    "qty": float(nos),
                    "uom": "Square FEET" if raw_type == "w" else "Kg",
                    "custom_calculated_qty__uom" : custom_qty_with_unit
                })

                has_operations = any(item.get(op, 0) > 0 for op in operation_fields)
                if has_operations:
                    for operation_key, operation_name in operation_fields.items():
                        if item.get(operation_key, 0):
                            for _ in range(item.get(operation_key, 0)):
                                new_bom.append("operations", {
                                    "operation": operation_name,
                                    "workstation":  frappe.db.get_value("Operation", operation_name, "workstation"),
									"time_in_mins": 1  # added
                                })
                else:
                    for operation_name in operation_fields.values():
                        new_bom.append("operations", {
                            "operation": operation_name,
                            "workstation": frappe.db.get_value("Operation", operation_name, "workstation"),
							"time_in_mins": 1  # added
                        })

                new_bom.insert()
                frappe.db.set_value("BOM Upload Table", item.get("name"), "bom_id", new_bom.name)
                new_bom.submit()
                frappe.db.commit()

                completed_boms += 1
                progress = int((completed_boms / total_boms) * 100)
                frappe.publish_realtime("bom_progress", {"message": f"Processing {completed_boms}/{total_boms} BOMs", "progress": progress},user=frappe.session.user)

        # Step 2: Create BOMs for parent items
        for item in bom_items:
            main_item_id = item.get('item_id')
            if main_item_id in parent_items:
                # main_item_id = item.get('item_id')
                item_id = frappe.get_value("Item", {"item_name": main_item_id}, "name")
                item_qty = item.get('item_quantity') or 1

                parent_bom_items = [i for i in bom_items if i.get('parent_item') == main_item_id]

                # Build sub-BOM component list
                components = []
                for child_item in parent_bom_items:
                    bom_id = frappe.db.get_value("BOM Upload Table", child_item.get("name"), "bom_id")
                    if bom_id:
                        components.append({
                            "bom_no": bom_id,
                            "qty": float(child_item.get('item_quantity') or 1),
                        })

                # Check for existing parent BOM
                existing_bom_name = find_matching_bom(item_id, components, float(item_qty), [], is_parent=True)

                if existing_bom_name:
                    frappe.db.set_value("BOM Upload Table", item.get("name"), "bom_id", existing_bom_name)
                    continue

                # Create new parent BOM
                new_bom = frappe.get_doc({
                    "doctype": "BOM",
                    "item": item_id,
                    "quantity": float(item_qty),
                    "company": "Effistack India Private Limited",
                    "items": []
                })

                for comp in components:
                    child_item_code = frappe.get_value("BOM", comp["bom_no"], "item")
                    new_bom.append("items", {
                        "item_code": child_item_code,
                        "qty": comp["qty"],
                        "bom_no": comp["bom_no"],
                        "uom": "Nos"
                    })

                new_bom.insert()
                frappe.db.set_value("BOM Upload Table", item.get("name"), "bom_id", new_bom.name)
                new_bom.submit()
                frappe.db.commit()

                completed_boms += 1
                progress = int((completed_boms / total_boms) * 100)
                frappe.publish_realtime("bom_progress", {"message": f"Processing {completed_boms}/{total_boms} BOMs", "progress": progress},user=frappe.session.user)

        frappe.publish_realtime("bom_progress", {"message": "BOM creation completed successfully!", "progress": 100},user=frappe.session.user)
        frappe.db.set_value("BOM Upload", doc.name, "custom_bom_created", 1)
        frappe.db.commit()

        frappe.enqueue(
            update_bom_item_mapping,
            bom_items=bom_items,
            queue='default',
            timeout=300
        )

        return {"status": "success", "message": "BOM created successfully"}

    except Exception as e:
        frappe.throw(f"Error occurred in creating final BOM: {str(e)}")

def find_matching_bom(item_id, components, quantity, operations_list, is_parent=False):
    """
    Checks if a BOM already exists for the given item with the specified raw materials or sub-BOMs,
    quantity, and operations.

    Parameters:
        item_id (str): The target item code.
        components (list):
            - For child BOM: [{'item_code': 'SHEET 98 x 3', 'qty': 2}]
            - For parent BOM: [{'bom_no': 'BOM-0001', 'qty': 2}, ...]
        quantity (int): BOM quantity.
        operations_list (list): ['Cutting', 'Bending', ...]
        is_parent (bool): If True, matches against sub-BOMs; else raw materials.

    Returns:
        str or None: Matching BOM name, or None if not found.
    """
    existing_boms = frappe.get_all("BOM", filters={"item": item_id, "is_active": 1}, fields=["name"])

    for bom in existing_boms:
        bom_doc = frappe.get_doc("BOM", bom.name)

        # 1. Match BOM quantity
        if bom_doc.quantity != quantity:
           continue

        # 2. Match items or sub-BOMs
        if len(bom_doc.items) != len(components):
            continue

        matched = True
        for comp in components:
            found = False
            for bom_item in bom_doc.items:
                if is_parent:
                    # Compare by sub-assembly BOM number
                    if bom_item.bom_no == comp["bom_no"] and bom_item.qty == comp["qty"]:
                        found = True
                        break
                else:
                    # Compare by raw material item code
                    if bom_item.item_code == comp["item_code"] and bom_item.qty == comp["qty"]:
                        found = True
                        break
            if not found:
                matched = False
                break

        if not matched:
            continue

        # 3. Match operations
        existing_ops = sorted([op.operation for op in bom_doc.operations])
        required_ops = sorted(operations_list)

        if existing_ops != required_ops:
            continue

        return bom_doc.name  # Found exact match

    return None  # No match

def update_bom_item_mapping(bom_items):
    try:
        for item in bom_items:
            item_id = item.get("item_id")
            raw_code = item.get("raw_material")

            if not item_id or not raw_code:
                continue

            # Check by name (which should be raw_code)
            existing_mapping = frappe.db.exists("BOM Item To Raw Material Type Mapping", item_id)

            if existing_mapping:
                frappe.db.set_value("BOM Item To Raw Material Type Mapping", item_id, {
                    "raw_material_code": raw_code
                })
            else:
                frappe.get_doc({
                    "doctype": "BOM Item To Raw Material Type Mapping",
                    "bom_item_type": item_id,
                    "raw_material_code": raw_code
                }).insert()

        frappe.db.commit()
    except Exception as e:
        frappe.throw(f"Error in Update Mapping....{frappe.get_traceback()}") 
