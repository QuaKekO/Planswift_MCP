"""PlanSwift MCP server (stdio).

Drives a running (or auto-launched) PlanSwift 10 through its documented COM
automation object (ProgID "PlanSwift9.PlanSwift", used by PlanSwift 9/10).
Tools that change the job are labelled [MODIFIES JOB].
"""
import os
import re
import tempfile
from typing import Optional

import pythoncom
import win32com.client
from mcp.server.fastmcp import FastMCP

PROGID = "PlanSwift9.PlanSwift"
JOBS_ROOT = "\\Storages\\Local\\Jobs"
# Large / noisy properties that are hidden unless include_all=True
NOISY = {"Form Layout", "DigitizerData", "Default Properties View", "Icon"}

mcp = FastMCP("planswift")


# ----------------------------------------------------------------- helpers
def _ps():
    """Attach to PlanSwift (launches it if it is not running)."""
    pythoncom.CoInitialize()
    return win32com.client.Dispatch(PROGID)


def _g(obj, name, *args):
    """COM members come through as methods on this late-bound object."""
    a = getattr(obj, name)
    return a(*args) if callable(a) else a


def _item(ps, path: str):
    it = ps.GetItem(path)
    if it is None:
        raise ValueError(f"Item not found: {path}")
    return it


def _job_path(ps, job: Optional[str]) -> str:
    """Resolve a job name/path; defaults to the job that is currently open."""
    if job:
        return job if job.startswith("\\") else f"{JOBS_ROOT}\\{job}"
    sel = ps.SelectedPage()
    if sel is not None:
        m = re.match(r"(\\Storages\\[^\\]+\\Jobs\\[^\\]+)", _g(sel, "FullPath"))
        if m:
            return m.group(1)
    # fall back: first job under Local\Jobs
    root = _item(ps, JOBS_ROOT)
    for i in range(int(_g(root, "ChildCount"))):
        c = root.ChildItem(i)
        if _g(c, "ItemType") == "Job":
            return _g(c, "FullPath")
    raise ValueError("No job found; open one first.")


def _props(it, include_all=False) -> dict:
    out = {}
    for i in range(int(_g(it, "PropertyCount"))):
        p = it.PropertyItem(i)
        name = _g(p, "Name")
        if not include_all and name in NOISY:
            continue
        out[name] = {
            "value": _g(p, "ResultAsString"),
            "formula": _g(p, "Formula"),
            "units": _g(p, "Units"),
        }
    return out


def _tree(it, depth, max_depth, props, cap):
    node = {
        "name": _g(it, "Name"),
        "type": _g(it, "ItemType"),
        "path": _g(it, "FullPath"),
    }
    for pn in props:
        node[pn] = _g(it, "GetPropertyResultAsString", pn, "")
    n = int(_g(it, "ChildCount"))
    node["child_count"] = n
    if depth < max_depth and n:
        node["children"] = [
            _tree(it.ChildItem(i), depth + 1, max_depth, props, cap)
            for i in range(min(n, cap))
        ]
        if n > cap:
            node["truncated"] = f"{n - cap} more children not shown"
    return node


# ------------------------------------------------------------------ tools
@mcp.tool()
def planswift_status() -> dict:
    """Connect to PlanSwift (starts it if closed) and report version, edition,
    whether a job is open, and the currently selected page."""
    ps = _ps()
    sel = ps.SelectedPage()
    return {
        "version": ps.CurrentVersion(),
        "edition": ps.Edition(),
        "job_open": bool(ps.IsJobOpen()),
        "selected_page": _g(sel, "FullPath") if sel is not None else None,
    }


@mcp.tool()
def list_jobs() -> list:
    """List jobs in PlanSwift's local job storage (name and path)."""
    ps = _ps()
    root = _item(ps, JOBS_ROOT)
    return [
        {"name": _g(c, "Name"), "path": _g(c, "FullPath")}
        for c in (root.ChildItem(i) for i in range(int(_g(root, "ChildCount"))))
        if _g(c, "ItemType") == "Job"
    ]


@mcp.tool()
def open_job(job: str) -> dict:
    """Open a job by name (e.g. 'Sample Plan') or full item path.
    Changes which job is shown in PlanSwift."""
    ps = _ps()
    path = job if job.startswith("\\") else f"{JOBS_ROOT}\\{job}"
    ok = bool(ps.OpenJob(path))
    return {"opened": ok, "path": path}


@mcp.tool()
def list_pages(job: Optional[str] = None) -> list:
    """List the plan pages of a job (defaults to the current job)."""
    ps = _ps()
    pages = _item(ps, _job_path(ps, job) + "\\Pages")
    return [
        {"name": _g(c, "Name"), "type": _g(c, "ItemType"), "path": _g(c, "FullPath"),
         "objects_on_page": int(_g(c, "ChildCount"))}
        for c in (pages.ChildItem(i) for i in range(int(_g(pages, "ChildCount"))))
    ]


@mcp.tool()
def select_page(page_path: str) -> bool:
    """Show a page in PlanSwift (full item path from list_pages)."""
    ps = _ps()
    _item(ps, page_path)
    ps.SetSelected(page_path, True)
    return True


@mcp.tool()
def list_takeoff_items(job: Optional[str] = None, max_depth: int = 1,
                       properties: str = "Qty,Default",
                       max_children: int = 200) -> dict:
    """Tree of takeoff items under the job's \\Takeoff folder with quantities.
    `properties` is a comma list of property names to read per item (default
    'Qty,Default'; Qty units are shown by get_item). max_depth 1 = takeoff
    items only, 2 = include their sections/assemblies."""
    ps = _ps()
    root = _item(ps, _job_path(ps, job) + "\\Takeoff")
    props = [p.strip() for p in properties.split(",") if p.strip()]
    return _tree(root, 0, max_depth, props, max_children)


@mcp.tool()
def get_item(path: str, include_all: bool = False) -> dict:
    """Read an item: type, child names and all properties (value, formula,
    units). Heavy fields (digitizer points, form layout) are hidden unless
    include_all=True."""
    ps = _ps()
    it = _item(ps, path)
    n = int(_g(it, "ChildCount"))
    return {
        "path": _g(it, "FullPath"), "name": _g(it, "Name"), "type": _g(it, "ItemType"),
        "guid": _g(it, "GUID"),
        "children": [{"name": _g(c, "Name"), "type": _g(c, "ItemType")}
                     for c in (it.ChildItem(i) for i in range(min(n, 200)))],
        "properties": _props(it, include_all),
    }


@mcp.tool()
def get_property(path: str, property_name: str) -> dict:
    """Read one property: calculated result and its formula."""
    ps = _ps()
    return {
        "result": ps.GetPropertyResultAsString(path, property_name, ""),
        "formula": ps.GetPropertyFormula(path, property_name),
    }


@mcp.tool()
def get_job_total(property_name: str = "Qty", item_type: str = "") -> float:
    """Sum a property (e.g. 'Qty', 'Area') over the whole open job, optionally
    limited to an item type such as 'Area' or 'Count'."""
    return float(_ps().GetJobTotal(property_name, item_type))


@mcp.tool()
def set_property(path: str, property_name: str, value: str) -> dict:
    """[MODIFIES JOB] Set a property's formula/value on an existing item
    (e.g. rename: property 'Name'; waste: 'Waste %'). Returns old and new."""
    ps = _ps()
    _item(ps, path)
    old = ps.GetPropertyFormula(path, property_name)
    ps.NewChangeGroup("MCP set_property")
    ps.SetPropertyFormula(path, property_name, value)
    ps.PostChanges()
    if property_name == "Name":  # renaming changes the item's path
        path = path.rsplit("\\", 1)[0] + "\\" + value
    return {"path": path, "old_formula": old,
            "new_formula": ps.GetPropertyFormula(path, property_name),
            "result": ps.GetPropertyResultAsString(path, property_name, "")}


@mcp.tool()
def create_item(parent_path: str, item_type: str, name: str = "",
                properties: Optional[dict] = None) -> dict:
    """[MODIFIES JOB] Create a child item under parent_path, e.g. parent
    '<job>\\Takeoff', item_type 'Area' / 'Linear' / 'Count' / 'Folder'.
    Optional `properties` {name: formula} are applied after creation.
    Only the item is created; drawing on a plan still needs the UI."""
    ps = _ps()
    _item(ps, parent_path)
    ps.NewChangeGroup("MCP create_item")
    it = ps.NewItem(parent_path, item_type, name)
    if it is None:
        ps.PostChanges()
        raise ValueError(f"PlanSwift refused to create '{item_type}' under {parent_path}")
    path = _g(it, "FullPath")
    for k, v in (properties or {}).items():
        ps.SetPropertyFormula(path, k, str(v))
    ps.PostChanges()
    return {"path": path, "type": _g(it, "ItemType")}


@mcp.tool()
def draw_takeoff(page_path: str, item_type: str, points: list, name: str = "",
                 existing_item_path: str = "") -> dict:
    """[MODIFIES JOB] Create a takeoff measurement on a plan page from points.
    item_type: 'Area' (3+ points), 'Linear' (2+ points) or 'Count' (1+ points).
    points: [[x, y], ...] in page pixel coordinates (as stored in
    DigitizerData; see get_item include_all=True on an existing section).
    Pass existing_item_path to add another section to an existing takeoff item
    instead of creating a new one. Returns the section's quantities."""
    mins = {"Area": 3, "Linear": 2, "Count": 1}
    if existing_item_path:
        ps = _ps(); parent = _item(ps, existing_item_path)
        item_type = _g(parent, "ItemType")
    if item_type not in mins:
        raise ValueError("item_type must be Area, Linear or Count")
    if len(points) < mins[item_type]:
        raise ValueError(f"{item_type} needs at least {mins[item_type]} point(s)")
    ps = _ps()
    page = _item(ps, page_path)
    guid = _g(page, "GUID")
    takeoff = _job_path(ps, None) + "\\Takeoff"
    ps.NewChangeGroup("MCP draw_takeoff")
    try:
        if existing_item_path:
            item_path = existing_item_path
        else:
            it = ps.NewItem(takeoff, item_type, name)
            if it is None:
                raise ValueError(f"Could not create {item_type} item")
            item_path = _g(it, "FullPath")
        n_existing = int(_g(_item(ps, item_path), "ChildCount"))
        sec = ps.NewSection(item_path, "Section" if n_existing == 0 else f"Section {n_existing + 1}")
        if sec is None:
            raise ValueError("Item does not accept sections")
        sp = _g(sec, "FullPath")
        ps.SetPropertyFormula(sp, "PageGUID", guid)
        for x, y in points:
            ps.NewPoint(sp, float(x), float(y))
    finally:
        ps.PostChanges()
    return {"item": item_path, "section": sp, "points": int(ps.PointCount(sp)),
            "section_qty": ps.GetPropertyResultAsString(sp, "Qty", ""),
            "item_qty": ps.GetPropertyResultAsString(item_path, "Qty", ""),
            "units": (_g(ps.GetProperty(sp, "Qty"), "Units")
                      if ps.GetProperty(sp, "Qty") is not None else "")}


@mcp.tool()
def delete_item(path: str, confirm: bool = False) -> dict:
    """[MODIFIES JOB, DESTRUCTIVE] Delete an item and its children. Must pass
    confirm=True (ask the user first)."""
    if not confirm:
        raise ValueError("Refusing: pass confirm=True after the user agrees.")
    ps = _ps()
    _item(ps, path)
    ps.NewChangeGroup("MCP delete_item")
    ok = bool(ps.DeleteItem(path))
    ps.PostChanges()
    return {"deleted": ok, "path": path}


@mcp.tool()
def export_takeoff_xlsx(output_path: str = "", job: Optional[str] = None,
                        properties: str = "Qty") -> dict:
    """Write the job's takeoff to an Excel file (one row per takeoff item and
    section: path, name, type, units, plus the requested properties).
    Default location: an "exports" folder next to server.py. Read-only for the job."""
    from openpyxl import Workbook
    ps = _ps()
    jp = _job_path(ps, job)
    root = _item(ps, jp + "\\Takeoff")
    props = [p.strip() for p in properties.split(",") if p.strip()]
    wb = Workbook(); ws = wb.active; ws.title = "Takeoff"
    ws.append(["Item", "Section", "Type", "Units"] + props)

    def row(it, parent_name):
        vals = []
        for pn in props:
            raw = _g(it, "GetPropertyResultAsString", pn, "")
            try:
                vals.append(float(raw))
            except ValueError:
                vals.append(raw)
        units = ""
        p = it.GetProperty(props[0]) if props else None
        if p is not None:
            units = _g(p, "Units")
        ws.append([parent_name or _g(it, "Name"), _g(it, "Name") if parent_name else "",
                   _g(it, "ItemType"), units] + vals)

    count = 0
    for i in range(int(_g(root, "ChildCount"))):
        top = root.ChildItem(i)
        row(top, None); count += 1
        if _g(top, "ItemType") == "Folder":
            continue
        for j in range(int(_g(top, "ChildCount"))):
            row(top.ChildItem(j), _g(top, "Name")); count += 1
    if not output_path:
        d = os.path.join(os.path.dirname(os.path.abspath(__file__)), "exports")
        os.makedirs(d, exist_ok=True)
        name = re.sub(r"[^\w .-]", "_", jp.split("\\")[-1])
        output_path = os.path.abspath(os.path.join(d, f"{name} takeoff.xlsx"))
    wb.save(output_path)
    return {"file": output_path, "rows": count}


@mcp.tool()
def screenshot(output_path: str = "") -> dict:
    """Save a screenshot of the PlanSwift monitor to a PNG/BMP file."""
    ps = _ps()
    if not output_path:
        output_path = os.path.join(tempfile.gettempdir(), "planswift_screen.png")
    ok = bool(ps.SaveScreenShot(output_path, False))
    return {"saved": ok, "file": output_path}


if __name__ == "__main__":
    mcp.run()
