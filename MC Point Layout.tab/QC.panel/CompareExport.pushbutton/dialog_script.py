# -*- coding: utf-8 -*-
"""Hanger CSV Compare.

Compares the original hanger layout CSV (the one loaded on the Trimble device) with a
new export, matching hangers by position (X, Y, Z). Both files use the fixed layout:

    Point Number, Y, X, Z, Description        (a header row in the file is optional)

Writes, to the folder you choose:
  <name>_Rev1.csv          NEW and MOVED hangers, with the header above, for the device
  <name>_Rev1_Deleted.csv  hangers that were removed (only written if there are any)

The counts are shown in the window. Nothing else is written to disk.

Does not touch the Revit model. Requires pyRevit (pyrevit.forms for the window).
DRAFT: a drafting aid. Review the results before loading anything on a field device.
"""
import os
import io
import sys
import math

try:
    unicode_type = unicode          # IronPython 2 / Python 2
except NameError:
    unicode_type = str

DELIMS = [",", ";", "\t", "|"]


# ================================ CORE START ================================
def to_text(v):
    if isinstance(v, unicode_type):
        return v
    try:
        return v.decode("utf-8")
    except Exception:
        return unicode_type(v)


def read_lines(path):
    """Read a text file as a list of lines. Tries UTF-8 (with or without BOM) then cp1252."""
    last = None
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with io.open(path, "r", encoding=enc) as fh:
                return fh.read().splitlines()
        except Exception as ex:
            last = ex
    raise Exception("Could not read {0}: {1}".format(path, last))


def split_line(line, delim):
    """Split one CSV line, honoring double quotes. (Quoted fields that contain line
    breaks are not supported.)"""
    out, cur, inq, i, n = [], [], False, 0, len(line)
    while i < n:
        ch = line[i]
        if inq:
            if ch == '"':
                if i + 1 < n and line[i + 1] == '"':
                    cur.append('"')
                    i += 1
                else:
                    inq = False
            else:
                cur.append(ch)
        else:
            if ch == '"':
                inq = True
            elif ch == delim:
                out.append("".join(cur))
                cur = []
            else:
                cur.append(ch)
        i += 1
    out.append("".join(cur))
    return out


def detect_delim(lines):
    for line in lines:
        if line.strip():
            counts = [(line.count(d), d) for d in DELIMS]
            counts.sort(reverse=True)
            return counts[0][1] if counts[0][0] > 0 else ","
    return ","


def parse_table(path):
    """Return (delimiter, rows) with blank lines removed."""
    lines = read_lines(path)
    delim = detect_delim(lines)
    rows = [split_line(l, delim) for l in lines if l.strip()]
    if not rows:
        raise Exception("{0} is empty.".format(os.path.basename(path)))
    return delim, rows


def is_number(s):
    try:
        float(s.strip())
        return True
    except Exception:
        return False


# Fixed CSV layout (hard-coded)
COLUMNS = ["Point Number", "Y", "X", "Z", "Description"]
IDX_ID, IDX_Y, IDX_X, IDX_Z = 0, 1, 2, 3
MOVE_TOLERANCE = 0.01                    # file units: moved if farther than this
INCLUDE_Z = False                        # False = movement and matching use X and Y only
MATCH_RADIUS = 2.0                       # file units: same hanger if within this
WRITE_HEADER = True                      # write the header row in the Changes and Deleted files


def has_header_row(rows):
    """The first row is a header when its X or Y cell is not a number."""
    first = rows[0]
    if len(first) <= max(IDX_X, IDX_Y):
        return True
    return not (is_number(first[IDX_X]) and is_number(first[IDX_Y]))


def load_points(rows, has_header):
    """Returns (points, skipped_count). Columns are the fixed layout."""
    start = 1 if has_header else 0
    pts, bad = [], 0
    for k in range(start, len(rows)):
        r = rows[k]
        try:
            x = float(r[IDX_X])
            y = float(r[IDX_Y])
            z = float(r[IDX_Z])
        except Exception:
            bad += 1
            continue
        pid = r[IDX_ID].strip() if len(r) > IDX_ID else ""
        pts.append({"raw": r, "id": pid, "x": x, "y": y, "z": z, "row": k + 1})
    return pts, bad


def dist(a, b, use_z):
    dx, dy = a["x"] - b["x"], a["y"] - b["y"]
    dz = (a["z"] - b["z"]) if use_z else 0.0
    return math.sqrt(dx * dx + dy * dy + dz * dz)


def new_result(mode):
    return {"mode": mode, "added": [], "deleted": [], "moved": [], "unchanged": [], "notes": []}


def compare_by_position(old, new, tol, radius, use_z):
    res = new_result("position")
    cell = max(radius, 1e-9)
    grid = {}
    for j, o in enumerate(old):
        grid.setdefault((int(math.floor(o["x"] / cell)), int(math.floor(o["y"] / cell))), []).append(j)
    pairs = []
    for i, p in enumerate(new):
        cx, cy = int(math.floor(p["x"] / cell)), int(math.floor(p["y"] / cell))
        for gx in (cx - 1, cx, cx + 1):
            for gy in (cy - 1, cy, cy + 1):
                for j in grid.get((gx, gy), ()):
                    d = dist(old[j], p, use_z)
                    if d <= radius:
                        pairs.append((d, i, j))
    pairs.sort()
    used_new, used_old, matched = set(), set(), []
    for d, i, j in pairs:
        if i in used_new or j in used_old:
            continue
        used_new.add(i)
        used_old.add(j)
        matched.append((old[j], new[i], d))
    id_changed = 0
    for o, p, d in matched:
        if o["id"] and p["id"] and o["id"] != p["id"]:
            id_changed += 1
        if d > tol:
            res["moved"].append((o, p, d))
        else:
            res["unchanged"].append((o, p))
    for i, p in enumerate(new):
        if i not in used_new:
            res["added"].append(p)
    for j, o in enumerate(old):
        if j not in used_old:
            res["deleted"].append(o)
    if id_changed:
        res["notes"].append("{0} matched hanger(s) have a different ID in the new file.".format(id_changed))
    return res


def quote(cell, delim):
    cell = to_text(cell)
    if delim in cell or '"' in cell or "\n" in cell or "\r" in cell:
        return '"' + cell.replace('"', '""') + '"'
    return cell


def line_of(cells, delim):
    return delim.join(quote(c, delim) for c in cells)


def fmt(v):
    return "{0:.4f}".format(v)


def unique_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.exists("{0} ({1}){2}".format(base, n, ext)):
        n += 1
    return "{0} ({1}){2}".format(base, n, ext)


def write_lines(path, lines):
    with io.open(path, "w", encoding="utf-8-sig", newline="") as fh:
        fh.write(to_text("\r\n".join(lines) + "\r\n"))


def safe_name(s):
    keep = "".join(ch if (ch.isalnum() or ch in "-_ .") else "_" for ch in s).strip()
    return keep or "Rev1"


def export_revision(res, delim, out_dir, base, rev):
    """Write the Changes and Deleted CSV files. Returns {label: path}."""
    rev = safe_name(rev)
    base = safe_name(base)
    paths = {}
    header = [line_of(COLUMNS, delim)] if WRITE_HEADER else []

    # Changes: NEW and MOVED rows, in new-file order
    changed = [(p["row"], p) for p in res["added"]] + [(n["row"], n) for (o, n, d) in res["moved"]]
    changed.sort(key=lambda t: t[0])
    lines = header + [line_of(p["raw"], delim) for _, p in changed]
    path = unique_path(os.path.join(out_dir, "{0}_{1}.csv".format(base, rev)))
    write_lines(path, lines)
    paths["Changes"] = path

    # Deleted: original rows that no longer exist
    if res["deleted"]:
        dl = header + [line_of(o["raw"], delim) for o in sorted(res["deleted"], key=lambda o: o["row"])]
        path = unique_path(os.path.join(out_dir, "{0}_{1}_Deleted.csv".format(base, rev)))
        write_lines(path, dl)
        paths["Deleted"] = path
    return paths


def summary_text(res, n_old, n_new, skipped_old, skipped_new):
    s = ("Original: {0} hangers. New: {1} hangers.\n"
         "New: {2}   Moved: {3}   Deleted: {4}   Unchanged: {5}").format(
        n_old, n_new, len(res["added"]), len(res["moved"]), len(res["deleted"]), len(res["unchanged"]))
    if skipped_old or skipped_new:
        s += "\nRows skipped (coordinates not numbers): original {0}, new {1}.".format(skipped_old, skipped_new)
    for note in res["notes"]:
        s += "\n" + note
    return s
# ================================= CORE END =================================


# ------------------------------- Window (pyRevit) -------------------------------
FORM_XAML = """
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Hanger CSV Compare (by position)" Width="600" SizeToContent="Height"
        WindowStartupLocation="CenterScreen" ResizeMode="NoResize"
        FontFamily="Arial" FontSize="13" Background="White" Foreground="Black">
  <StackPanel Margin="18">
    <TextBlock Text="Compare the original layout CSV with a new export, by position" FontWeight="Bold" FontSize="15"/>
    <TextBlock FontSize="11" Margin="0,4,0,0" TextWrapping="Wrap"
               Text="Hangers are matched by their location (Y, X, Z), not by Point Number. Columns: Point Number, Y, X, Z, Description"/>
    <Border Height="3" Background="#FFE716" Margin="0,8,0,10"/>

    <TextBlock Text="Original CSV (currently on the device)" FontWeight="Bold"/>
    <Grid Margin="0,4,0,8">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBox x:Name="old_box" Padding="4" BorderBrush="Black"/>
      <Button Grid.Column="1" Content="Browse" Width="80" Margin="6,0,0,0" Background="White" BorderBrush="Black" Click="on_browse_old"/>
    </Grid>

    <TextBlock Text="New CSV (with the changes)" FontWeight="Bold"/>
    <Grid Margin="0,4,0,8">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBox x:Name="new_box" Padding="4" BorderBrush="Black" LostFocus="on_new_changed"/>
      <Button Grid.Column="1" Content="Browse" Width="80" Margin="6,0,0,0" Background="White" BorderBrush="Black" Click="on_browse_new"/>
    </Grid>

    <Border Height="3" Background="#FFE716" Margin="0,4,0,8"/>
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="80"/><ColumnDefinition Width="110"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <TextBlock Text="Revision" VerticalAlignment="Center"/>
      <TextBox x:Name="rev_box" Grid.Column="1" Text="Rev1" Padding="3" BorderBrush="Black"/>
    </Grid>
    <TextBlock Text="Save to folder (starts as the new CSV's folder; use Browse to change)" Margin="0,8,0,0"/>
    <Grid Margin="0,4,0,0">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBox x:Name="out_box" Padding="4" BorderBrush="Black"/>
      <Button Grid.Column="1" Content="Browse" Width="80" Margin="6,0,0,0" Background="White" BorderBrush="Black" Click="on_browse_out"/>
    </Grid>
    <CheckBox x:Name="open_check" Content="Open the folder when done" IsChecked="True" Margin="0,8,0,0"/>

    <TextBlock x:Name="error_text" FontWeight="Bold" TextWrapping="Wrap" Margin="0,10,0,0"/>
    <TextBlock x:Name="result_text" TextWrapping="Wrap" Margin="0,6,0,0"/>

    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button Content="Close" Width="80" Height="28" Margin="0,0,8,0" Background="White" BorderBrush="Black" IsCancel="True" Click="on_close"/>
      <Button Content="Compare and export" Width="150" Height="28" FontWeight="Bold" Background="#FFE716" BorderBrush="Black" IsDefault="True" Click="on_compare"/>
    </StackPanel>
  </StackPanel>
</Window>
"""


def build_main():
    from pyrevit import forms

    class CompareForm(forms.WPFWindow):
        def __init__(self):
            forms.WPFWindow.__init__(self, FORM_XAML, literal_string=True)
            self._auto_out = ""      # last folder filled in automatically from the new CSV

        def _sync_out_folder(self):
            """Fill the save folder with the new CSV's folder, unless the user chose another one."""
            path = self.new_box.Text.strip()
            if not path:
                return
            folder = os.path.dirname(path)
            current = self.out_box.Text.strip()
            if folder and (not current or current == self._auto_out):
                self.out_box.Text = folder
                self._auto_out = folder

        def on_browse_old(self, sender, args):
            path = forms.pick_file(file_ext="csv")
            if path:
                self.old_box.Text = path

        def on_browse_new(self, sender, args):
            path = forms.pick_file(file_ext="csv")
            if path:
                self.new_box.Text = path
                self._sync_out_folder()

        def on_new_changed(self, sender, args):
            self._sync_out_folder()

        def on_browse_out(self, sender, args):
            folder = forms.pick_folder()
            if folder:
                self.out_box.Text = folder

        def on_close(self, sender, args):
            self.Close()

        def on_compare(self, sender, args):
            self.error_text.Text = ""
            self.result_text.Text = ""
            try:
                old_path = self.old_box.Text.strip()
                new_path = self.new_box.Text.strip()
                if not os.path.isfile(old_path):
                    raise Exception("Choose the original CSV.")
                if not os.path.isfile(new_path):
                    raise Exception("Choose the new CSV.")

                tol = MOVE_TOLERANCE
                radius = MATCH_RADIUS
                use_z = INCLUDE_Z
                rev = self.rev_box.Text.strip() or "Rev1"

                delim_o, rows_o = parse_table(old_path)
                delim_n, rows_n = parse_table(new_path)
                for name, rows in (("original", rows_o), ("new", rows_n)):
                    if max(len(r) for r in rows) <= IDX_Z:
                        raise Exception("The {0} CSV needs at least 4 columns: {1}.".format(
                            name, ", ".join(COLUMNS)))
                old, bad_o = load_points(rows_o, has_header_row(rows_o))
                new, bad_n = load_points(rows_n, has_header_row(rows_n))
                if not old:
                    raise Exception("No hangers could be read from the original CSV.")
                if not new:
                    raise Exception("No hangers could be read from the new CSV.")

                res = compare_by_position(old, new, tol, radius, use_z)

                out_dir = self.out_box.Text.strip() or os.path.dirname(new_path)
                if not os.path.isdir(out_dir):
                    raise Exception("The save folder does not exist.")
                base = os.path.splitext(os.path.basename(new_path))[0]
                paths = export_revision(res, delim_n, out_dir, base, rev)

                text = summary_text(res, len(old), len(new), bad_o, bad_n)
                text += "\nSaved to: " + out_dir
                for label in ("Changes", "Deleted"):
                    if label in paths:
                        text += "\n  " + os.path.basename(paths[label])
                self.result_text.Text = text
                if self.open_check.IsChecked:
                    try:
                        os.startfile(out_dir)
                    except Exception:
                        pass
            except Exception as ex:
                self.error_text.Text = str(ex)

    CompareForm().show_dialog()


if __name__ == "__main__" or "__revit__" in globals():
    try:
        build_main()
    except Exception as ex:
        try:
            from pyrevit import forms
            forms.alert("Hanger CSV Compare could not start: {0}".format(ex))
        except Exception:
            raise