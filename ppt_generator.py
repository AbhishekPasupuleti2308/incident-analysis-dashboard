"""
PowerPoint Report Generator for Kyndryl Bridge Intelligence
Uses placeholder-based replacement: {{placeholder_name}}
"""

import os
import re
import random

# Try to import python-pptx
PPTX_AVAILABLE = False
PPTX_ERROR = None

try:
    from pptx import Presentation
    PPTX_AVAILABLE = True
except ImportError as e:
    PPTX_ERROR = f"ImportError: {str(e)}"
except Exception as e:
    PPTX_ERROR = f"Unexpected error: {str(e)}"

print(f"[ppt_generator] PPTX_AVAILABLE = {PPTX_AVAILABLE}, Error = {PPTX_ERROR}")


def _format_number(n):
    """Format number with commas."""
    if n is None:
        return "0"
    try:
        return f"{int(n):,}"
    except (ValueError, TypeError):
        return str(n)


def _format_pct(value):
    """Format percentage value (number only, no % sign)."""
    if value is None:
        return "0.0"
    try:
        return f"{float(value):.1f}"
    except (ValueError, TypeError):
        return str(value)


def _replace_placeholders_in_shape(shape, replacements):
    """Replace all {{placeholder}} in a shape's text, handling split runs."""
    if not shape.has_text_frame:
        return
    
    for paragraph in shape.text_frame.paragraphs:
        if not paragraph.runs:
            continue
        
        # Concatenate all runs to get full text
        full_text = ''.join(run.text for run in paragraph.runs)
        
        # Check if this paragraph has any placeholders
        if '{{' not in full_text:
            continue
        
        # Do all replacements
        new_text = full_text
        for placeholder, value in replacements.items():
            new_text = new_text.replace(placeholder, str(value))
        
        # If text changed, update the paragraph
        if new_text != full_text:
            # Put all text in first run, clear the rest
            paragraph.runs[0].text = new_text
            for run in paragraph.runs[1:]:
                run.text = ""


def _replace_placeholders_in_slide(slide, replacements):
    """Replace all placeholders in all shapes on a slide."""
    for shape in slide.shapes:
        _replace_placeholders_in_shape(shape, replacements)


def _delete_slide(prs, slide_index):
    """Delete a slide from the presentation by index."""
    slide_id = prs.slides._sldIdLst[slide_index].rId
    prs.part.drop_rel(slide_id)
    del prs.slides._sldIdLst[slide_index]


def generate_ppt_report(
    account_name: str,
    incident_data: dict = None,
    incident_scope: str = "overall",
    change_data: dict = None,
    change_scope: str = "overall",
    service_request_data: dict = None,
    eol_eos_data: dict = None,
    template_path: str = None,
    output_path: str = None,
    include_incidents: bool = True,
    include_changes: bool = True,
    include_service_requests: bool = True,
    include_eol_eos: bool = True
) -> str:
    """
    Generate a PowerPoint report using placeholder replacement.
    Slides are deleted if their data is not included.
    
    Template structure (expected):
    - Slide 1: Title
    - Slide 2: Incidents
    - Slide 3: Service Requests
    - Slide 4: Changes
    - Slide 5: Modernize (EOL/EOS)
    - Slide 6: Backup/Appendix
    """
    if not PPTX_AVAILABLE:
        raise ImportError("python-pptx is not installed. Install with: pip install python-pptx")
    
    if not template_path:
        template_path = "template.pptx"
    
    if not output_path:
        output_path = f"outputs/{account_name.replace(' ', '_')}_Report.pptx"
    
    # Load template
    prs = Presentation(template_path)
    
    # Build replacement dictionary
    replacements = {"{{customer_name}}": account_name}
    
    # Add incident replacements
    if incident_data and include_incidents:
        inc_replacements = _build_incident_replacements(incident_data, incident_scope)
        replacements.update(inc_replacements)
    
    # Add service request replacements
    if service_request_data and include_service_requests:
        sr_replacements = _build_sr_replacements(service_request_data)
        replacements.update(sr_replacements)
    
    # Add change replacements
    if change_data and include_changes:
        chg_replacements = _build_change_replacements(change_data, change_scope)
        replacements.update(chg_replacements)
    
    # Add EOL/EOS replacements
    if eol_eos_data and include_eol_eos:
        eol_replacements = _build_eol_replacements(eol_eos_data)
        replacements.update(eol_replacements)
    
    # Replace placeholders in all slides
    for slide in prs.slides:
        _replace_placeholders_in_slide(slide, replacements)
    
    # Delete slides that aren't included (work backwards to preserve indices)
    # Slide indices: 0=Title, 1=Incidents, 2=SR, 3=Changes, 4=Modernize, 5=Backup
    slides_to_delete = []
    
    if not include_eol_eos or not eol_eos_data:
        slides_to_delete.append(4)  # Modernize slide
    if not include_changes or not change_data:
        slides_to_delete.append(3)  # Changes slide
    if not include_service_requests or not service_request_data:
        slides_to_delete.append(2)  # SR slide
    if not include_incidents or not incident_data:
        slides_to_delete.append(1)  # Incidents slide
    
    # Delete in reverse order to preserve indices
    for idx in sorted(slides_to_delete, reverse=True):
        if idx < len(prs.slides):
            _delete_slide(prs, idx)
    
    # Ensure output directory exists
    os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else ".", exist_ok=True)
    
    # Save
    prs.save(output_path)
    return output_path


def _build_incident_replacements(data, scope):
    """Build replacement dict for incident placeholders."""
    replacements = {}
    
    # Get the right analysis based on scope
    if scope == "managed":
        analysis = data.get("managed_analysis") or data.get("complete")
    elif scope == "nonManaged":
        analysis = data.get("non_managed_analysis") or data.get("complete")
    else:
        analysis = data.get("complete")
    
    if not analysis:
        return {
            "{{total_tickets}}": "0",
            "{{automation_pct}}": "0.0",
            "{{automation_count}}": "0",
            "{{top_categories}}": "N/A",
            "{{top_categories_pct}}": "0",
            "{{inc_savings_range}}": "N/A",
            "{{inc_time_savings}}": "0",
            "{{currently_automated_count}}": "0",
            "{{currently_automated_pct}}": "0.0",
        }
    
    # Extract data - handle different possible structures
    metadata = analysis.get("metadata", {})
    total_tickets = metadata.get("total_tickets", 0)
    
    # Get automation data from automation_opportunity (the actual key from analysis_core.py)
    automation = analysis.get("automation_opportunity", {})
    
    # The key is automation_opportunity_count and automation_opportunity_percentage
    automatable_count = automation.get("automation_opportunity_count", 0)
    automation_pct = automation.get("automation_opportunity_percentage", 0.0)
    
    # Get currently automated count (tickets with remediation closure codes)
    currently_automated_count = automation.get("currently_automated_count", 0)
    currently_automated_pct = automation.get("currently_automated_percentage", 0.0)
    
    # Fallback: try other possible field names
    if automatable_count == 0:
        automatable_count = automation.get("automatable_count", 0)
    if automatable_count == 0:
        automatable_count = automation.get("total_automatable", 0)
    
    # Recalculate percentage if we got count but not percentage
    if automatable_count > 0 and automation_pct == 0 and total_tickets > 0:
        automation_pct = round(automatable_count / total_tickets * 100, 1)
    
    # Time savings: automatable tickets * 0.5 hours
    time_savings_hours = int(automatable_count * 0.5)
    
    # Savings range estimate (£15-£35 per hour)
    savings_low = time_savings_hours * 15
    savings_high = time_savings_hours * 35
    
    if savings_low >= 1000000:
        savings_range = f"{savings_low/1000000:.1f}M - £{savings_high/1000000:.1f}M"
    elif savings_low >= 1000:
        savings_range = f"{savings_low/1000:.0f}K - £{savings_high/1000:.0f}K"
    else:
        savings_range = f"{savings_low:,} - £{savings_high:,}"
    
    # Get top categories - use the new pre-calculated values from analysis_core.py
    # These are now correctly calculated as % of automatable tickets, not total tickets
    top_cats = automation.get("top_categories_names", "")
    top_categories_pct = automation.get("top_categories_percentage", 0)
    
    # Fallback to calculating from opportunities_by_category if new fields not available
    if not top_cats:
        categories = automation.get("opportunities_by_category", {})
        if categories and automatable_count > 0:
            sorted_cats = sorted(categories.items(), key=lambda x: x[1], reverse=True)[:3]
            top_3_count = sum([cat[1] for cat in sorted_cats])
            # FIXED: Calculate percentage based on automatable tickets, not total tickets
            top_categories_pct = round(top_3_count / automatable_count * 100)
            top_cats = ", ".join([cat[0] for cat in sorted_cats])
        else:
            top_cats = "N/A"
            top_categories_pct = 0
    
    replacements = {
        "{{total_tickets}}": _format_number(total_tickets),
        "{{automation_pct}}": _format_pct(automation_pct),
        "{{automation_count}}": _format_number(automatable_count),
        "{{top_categories}}": top_cats,
        "{{top_categories_pct}}": str(int(top_categories_pct)),
        "{{inc_savings_range}}": savings_range,
        "{{inc_time_savings}}": _format_number(time_savings_hours),
        "{{currently_automated_count}}": _format_number(currently_automated_count),
        "{{currently_automated_pct}}": _format_pct(currently_automated_pct),
    }
    
    return replacements


def _build_sr_replacements(data):
    """Build replacement dict for service request placeholders."""
    if not data:
        return {}
    
    total = data.get("total", 0)
    auto_pct = data.get("automation_opportunity_pct", 0)
    auto_count = data.get("automation_opportunity_count", 0)
    
    # Time savings: automatable SRs * 0.5 hours
    time_savings_hours = int(auto_count * 0.5)
    
    # Savings range estimate
    savings_low = time_savings_hours * 15
    savings_high = time_savings_hours * 35
    
    if savings_low >= 1000000:
        savings_range = f"{savings_low/1000000:.1f}M - £{savings_high/1000000:.1f}M"
    elif savings_low >= 1000:
        savings_range = f"{savings_low/1000:.0f}K - £{savings_high/1000:.0f}K"
    else:
        savings_range = f"{savings_low:,} - £{savings_high:,}"
    
    # Get categories and calculate with "Other" grouping
    categories = data.get("categories", {})
    sorted_cats = sorted(categories.items(), key=lambda x: x[1], reverse=True)
    
    # Take top 5 categories, group rest as "Other"
    top_5 = sorted_cats[:5]
    remaining = sorted_cats[5:]
    other_count = sum([c[1] for c in remaining])
    
    # Build final categories list (top 5 + Other if needed)
    final_cats = list(top_5)
    if other_count > 0:
        final_cats.append(("Other", other_count))
    
    # Calculate percentages that add up to 100
    total_in_cats = sum([c[1] for c in final_cats])
    
    replacements = {
        "{{sr_total}}": _format_number(total),
        "{{sr_automation_pct}}": _format_pct(auto_pct),
        "{{sr_time_savings}}": _format_number(time_savings_hours),
        "{{sr_savings_range}}": savings_range,
    }
    
    # Add category placeholders (cat1 through cat6)
    for i in range(6):
        if i < len(final_cats):
            cat_name, cat_count = final_cats[i]
            # Calculate percentage based on total in categories for accurate display
            cat_pct = round(cat_count / total_in_cats * 100) if total_in_cats > 0 else 0
            replacements[f"{{{{sr_cat{i+1}_name}}}}"] = cat_name
            replacements[f"{{{{sr_cat{i+1}_pct}}}}"] = f"{cat_pct}"
        else:
            replacements[f"{{{{sr_cat{i+1}_name}}}}"] = ""
            replacements[f"{{{{sr_cat{i+1}_pct}}}}"] = "0"
    
    return replacements


def _build_change_replacements(data, scope):
    """Build replacement dict for change management placeholders."""
    # Get the right analysis based on scope
    if scope == "managed":
        analysis = data.get("managed_analysis") or data.get("overall_analysis") or data
    elif scope == "nonManaged":
        analysis = data.get("non_managed_analysis") or data.get("overall_analysis") or data
    else:
        analysis = data.get("overall_analysis") or data
    
    if not analysis:
        return {
            "{{total_changes}}": "0",
            "{{closed_changes}}": "0",
            "{{failed_changes}}": "0",
            "{{cfr_pct}}": "0.0",
        }
    
    total = analysis.get("total", 0)
    closed = analysis.get("closed_count", 0)
    failed = analysis.get("failed_count", 0)
    cfr = analysis.get("cfr", 0)
    
    return {
        "{{total_changes}}": _format_number(total),
        "{{closed_changes}}": _format_number(closed),
        "{{failed_changes}}": _format_number(failed),
        "{{cfr_pct}}": _format_pct(cfr),
    }


def _build_eol_replacements(data):
    """Build replacement dict for EOL/EOS/Extended Support/EOES placeholders."""
    if not data:
        return {}
    
    summary = data.get("summary", {})
    os_breakdown = data.get("os_breakdown", {})
    
    # Aggregate by broader categories: Windows, RHEL (RedHat/Linux), Cisco, Others
    broader_categories = {
        "Windows": {"total": 0, "eol": 0, "eos": 0, "extended_support": 0, "eoes": 0},
        "RHEL": {"total": 0, "eol": 0, "eos": 0, "extended_support": 0, "eoes": 0},
        "Cisco": {"total": 0, "eol": 0, "eos": 0, "extended_support": 0, "eoes": 0},
        "Others": {"total": 0, "eol": 0, "eos": 0, "extended_support": 0, "eoes": 0},
    }
    
    # Detailed OS breakdown for granular charts
    detailed_os_data = []
    
    # Collect EOL/EOS examples for the slide
    eol_eos_examples = []
    
    for os_name, info in os_breakdown.items():
        os_name_str = str(os_name)
        os_lower = os_name_str.lower()
        count = info.get("count", 0)
        eol_count = info.get("eol_count", 0)
        eos_count = info.get("eos_count", 0)
        extended_support_count = info.get("extended_support_count", 0)
        eoes_count = info.get("eoes_count", 0)
        
        # Get full name and version for better examples
        os_full_name = info.get("osname_full", "")
        os_version = info.get("osversion", "")
        
        # Add to detailed breakdown
        detailed_os_data.append({
            "os_name": os_name_str,
            "os_full_name": os_full_name or os_name_str,
            "total": count,
            "eol": eol_count,
            "eos": eos_count,
            "extended_support": extended_support_count,
            "eoes": eoes_count,
        })
        
        # Categorize by broader OS family
        # Use full osname for better matching
        match_str = (os_full_name or os_name_str).lower()
        
        # Windows detection
        if "windows" in match_str or "win server" in match_str:
            broader_categories["Windows"]["total"] += count
            broader_categories["Windows"]["eol"] += eol_count
            broader_categories["Windows"]["eos"] += eos_count
            broader_categories["Windows"]["extended_support"] += extended_support_count
            broader_categories["Windows"]["eoes"] += eoes_count
            if eol_count > 0 or eos_count > 0 or extended_support_count > 0 or eoes_count > 0:
                display_name = os_full_name if os_full_name else os_name_str
                eol_eos_examples.append((display_name, eol_count + eos_count + extended_support_count + eoes_count, "windows"))
        # Cisco detection - check before generic "ios"
        elif ("cisco" in match_str or 
              match_str.startswith("ios") or
              "nx-os" in match_str or 
              "nxos" in match_str or
              "aci" in match_str and "cisco" in os_lower):
            broader_categories["Cisco"]["total"] += count
            broader_categories["Cisco"]["eol"] += eol_count
            broader_categories["Cisco"]["eos"] += eos_count
            broader_categories["Cisco"]["extended_support"] += extended_support_count
            broader_categories["Cisco"]["eoes"] += eoes_count
            if eol_count > 0 or eos_count > 0 or extended_support_count > 0 or eoes_count > 0:
                display_name = os_full_name if os_full_name else os_name_str
                eol_eos_examples.append((display_name, eol_count + eos_count + extended_support_count + eoes_count, "cisco"))
        # Linux/RHEL detection - expanded
        elif ("linux" in match_str or 
              "red hat" in match_str or 
              "redhat" in match_str or
              "rhel" in match_str or 
              "centos" in match_str or 
              "ubuntu" in match_str or
              "debian" in match_str or
              "suse" in match_str or
              "oracle linux" in match_str or
              "fedora" in match_str or
              "amazon linux" in match_str or
              "alpine" in match_str):
            broader_categories["RHEL"]["total"] += count
            broader_categories["RHEL"]["eol"] += eol_count
            broader_categories["RHEL"]["eos"] += eos_count
            broader_categories["RHEL"]["extended_support"] += extended_support_count
            broader_categories["RHEL"]["eoes"] += eoes_count
            if eol_count > 0 or eos_count > 0 or extended_support_count > 0 or eoes_count > 0:
                display_name = os_full_name if os_full_name else os_name_str
                eol_eos_examples.append((display_name, eol_count + eos_count + extended_support_count + eoes_count, "rhel"))
        else:
            broader_categories["Others"]["total"] += count
            broader_categories["Others"]["eol"] += eol_count
            broader_categories["Others"]["eos"] += eos_count
            broader_categories["Others"]["extended_support"] += extended_support_count
            broader_categories["Others"]["eoes"] += eoes_count
            if eol_count > 0 or eos_count > 0 or extended_support_count > 0 or eoes_count > 0:
                display_name = os_full_name if os_full_name else os_name_str
                eol_eos_examples.append((display_name, eol_count + eos_count + extended_support_count + eoes_count, "others"))
    
    # Build examples string - sort by count and pick top examples
    eol_eos_examples.sort(key=lambda x: x[1], reverse=True)
    
    # Format examples nicely: "count OS_name"
    selected_examples = []
    seen_names = set()
    
    for ex in eol_eos_examples:
        display_name = ex[0].strip()
        count = ex[1]
        
        # Skip duplicates
        name_key = display_name.lower()
        if name_key in seen_names:
            continue
        seen_names.add(name_key)
        
        # Clean up the display name - title case and remove "microsoft" prefix
        clean_name = display_name
        if clean_name.lower().startswith("microsoft "):
            clean_name = clean_name[10:]  # Remove "microsoft "
        # Title case
        clean_name = clean_name.title()
        
        selected_examples.append(f"{count} {clean_name}")
        
        if len(selected_examples) >= 5:
            break
    
    examples_str = ", ".join(selected_examples) if selected_examples else "Various OS versions"
    
    # Remove zero entries from broader categories
    broader_categories = {k: v for k, v in broader_categories.items() if v["total"] > 0}
    
    # Sort detailed OS data by total count
    detailed_os_data.sort(key=lambda x: x["total"], reverse=True)
    
    replacements = {
        "{{total_servers}}": _format_number(summary.get("total_servers", 0)),
        "{{total_eol_servers}}": _format_number(summary.get("eol_count", 0)),
        "{{total_eos_servers}}": _format_number(summary.get("eos_count", 0)),
        "{{total_extended_support_servers}}": _format_number(summary.get("extended_support_count", 0)),
        "{{total_eoes_servers}}": _format_number(summary.get("eoes_count", 0)),
        "{{eol_eos_examples}}": examples_str,
    }
    
    # Add broader category placeholders
    for cat_name in ["Windows", "RHEL", "Cisco", "Others"]:
        cat_data = broader_categories.get(cat_name, {"total": 0, "eol": 0, "eos": 0, "extended_support": 0, "eoes": 0})
        prefix = cat_name.lower()
        replacements[f"{{{{{prefix}_total}}}}"] = _format_number(cat_data["total"])
        replacements[f"{{{{{prefix}_eol_servers}}}}"] = _format_number(cat_data["eol"])
        replacements[f"{{{{{prefix}_eos_servers}}}}"] = _format_number(cat_data["eos"])
        replacements[f"{{{{{prefix}_extended_support_servers}}}}"] = _format_number(cat_data["extended_support"])
        replacements[f"{{{{{prefix}_eoes_servers}}}}"] = _format_number(cat_data["eoes"])
    
    # Add the structured data for graph generation (stored in data dict)
    # This will be used by the frontend for Plotly charts
    data["broader_categories"] = broader_categories
    data["detailed_os_data"] = detailed_os_data[:15]  # Top 15 for readability
    
    return replacements


# ============================================
# Flask Route Integration
# ============================================

def get_ppt_generation_options(
    has_incidents: bool = False,
    has_changes: bool = False,
    has_service_requests: bool = False,
    has_eol_eos: bool = False,
    has_incident_sso_split: bool = False,
    has_change_sso_split: bool = False,
    has_sr_sso_split: bool = False
) -> dict:
    """Get available PPT generation options based on uploaded data."""
    if not PPTX_AVAILABLE:
        return {
            "error": PPTX_ERROR or "python-pptx not installed",
            "install_command": "pip install python-pptx",
            "pptx_available": False
        }
    
    options = {
        "incidents": None,
        "changes": None,
        "service_requests": None,
        "eol_eos": has_eol_eos,
        "pptx_available": True,
    }
    
    if has_incidents:
        options["incidents"] = {"scopes": ["overall"]}
        if has_incident_sso_split:
            options["incidents"]["scopes"].extend(["managed", "nonManaged"])
    
    if has_changes:
        options["changes"] = {"scopes": ["overall"]}
        if has_change_sso_split:
            options["changes"]["scopes"].extend(["managed", "nonManaged"])
    
    if has_service_requests:
        options["service_requests"] = {"scopes": ["overall"]}
        if has_sr_sso_split:
            options["service_requests"]["scopes"].extend(["managed", "nonManaged"])
    
    return options


if __name__ == "__main__":
    print("PPT Generator module loaded successfully")
    print(f"python-pptx available: {PPTX_AVAILABLE}")
