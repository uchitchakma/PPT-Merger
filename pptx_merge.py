import os
import posixpath
import re
import shutil
import tempfile
import zipfile
from collections import defaultdict
from io import BytesIO
from typing import Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
APP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
SLIDE_MASTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
SLIDE_MASTER_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"

NAMESPACES = {
    "ct": CT_NS,
    "rel": REL_NS,
    "p": P_NS,
    "r": R_NS,
    "app": APP_NS,
    "vt": VT_NS,
}

ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)


def merge_pptx_files(paths: list[str]) -> BytesIO:
    """Return a BytesIO containing all PPTX files merged sequentially."""

    if len(paths) == 1:
        buffer = BytesIO()
        with open(paths[0], "rb") as src:
            buffer.write(src.read())
        buffer.seek(0)
        return buffer

    with tempfile.TemporaryDirectory(prefix="pptx-merge-") as working_dir:
        base_dir = os.path.join(working_dir, "base")
        _extract_pptx(paths[0], base_dir)
        merger = PackageMerger(base_dir)

        for index, extra in enumerate(paths[1:], start=1):
            src_dir = os.path.join(working_dir, f"src_{index}")
            _extract_pptx(extra, src_dir)
            merger.append_package(src_dir)

        merger.finalize()
        output_path = os.path.join(working_dir, "merged.pptx")
        _zip_directory(base_dir, output_path)

        buffer = BytesIO()
        with open(output_path, "rb") as merged_file:
            buffer.write(merged_file.read())
        buffer.seek(0)
        return buffer


class ContentTypesDoc:
    def __init__(self, root_dir: str):
        self.path = os.path.join(root_dir, "[Content_Types].xml")
        self.tree = ET.parse(self.path)
        self.root = self.tree.getroot()

    def get_info(self, partname: str) -> Tuple[str, bool, Optional[str]]:
        partname = _ensure_partname(partname)
        override = self.root.find(f"ct:Override[@PartName='{partname}']", NAMESPACES)
        if override is not None:
            return override.attrib["ContentType"], True, None

        ext = posixpath.splitext(partname)[1].lstrip(".").lower()
        default = self.root.find(f"ct:Default[@Extension='{ext}']", NAMESPACES)
        if default is None:
            raise KeyError(f"No content type for {partname}")
        return default.attrib["ContentType"], False, ext

    def ensure_override(self, partname: str, content_type: str):
        partname = _ensure_partname(partname)
        override = self.root.find(f"ct:Override[@PartName='{partname}']", NAMESPACES)
        if override is None:
            ET.SubElement(
                self.root,
                f"{{{CT_NS}}}Override",
                PartName=partname,
                ContentType=content_type,
            )

    def ensure_default(self, extension: str, content_type: str):
        extension = extension.lower()
        default = self.root.find(f"ct:Default[@Extension='{extension}']", NAMESPACES)
        if default is None:
            ET.SubElement(
                self.root,
                f"{{{CT_NS}}}Default",
                Extension=extension,
                ContentType=content_type,
            )

    def save(self):
        self.tree.write(self.path, xml_declaration=True, encoding="utf-8")

    def remove_part(self, partname: str):
        partname = _ensure_partname(partname)
        override = self.root.find(f"ct:Override[@PartName='{partname}']", NAMESPACES)
        if override is not None:
            self.root.remove(override)


class AppPropertiesDoc:
    def __init__(self, root_dir: str):
        self.path = os.path.join(root_dir, "docProps/app.xml")
        self.tree = ET.parse(self.path)
        self.root = self.tree.getroot()

    def apply_slide_titles(self, titles: List[str]):
        self._set_slides_count(len(titles))
        prefix_len = self._set_heading_pairs(len(titles))
        self._set_titles_vector(titles, prefix_len)
        self.tree.write(self.path, xml_declaration=True, encoding="utf-8")

    def _set_slides_count(self, count: int):
        slides_elem = self.root.find("app:Slides", NAMESPACES)
        if slides_elem is None:
            slides_elem = ET.SubElement(self.root, f"{{{APP_NS}}}Slides")
        slides_elem.text = str(count)

        hidden_elem = self.root.find("app:HiddenSlides", NAMESPACES)
        if hidden_elem is None:
            hidden_elem = ET.SubElement(self.root, f"{{{APP_NS}}}HiddenSlides")
        hidden_elem.text = "0"

    def _set_heading_pairs(self, slide_count: int) -> int:
        heading_pairs = self.root.find("app:HeadingPairs", NAMESPACES)
        if heading_pairs is None:
            heading_pairs = ET.SubElement(self.root, f"{{{APP_NS}}}HeadingPairs")

        vector = heading_pairs.find("vt:vector", NAMESPACES)
        if vector is None:
            vector = ET.SubElement(heading_pairs, f"{{{VT_NS}}}vector", baseType="variant", size="0")

        variants = vector.findall("vt:variant", NAMESPACES)
        prefix_total = 0
        updated = False
        idx = 0
        while idx < len(variants):
            lpstr = variants[idx].find("vt:lpstr", NAMESPACES)
            if lpstr is not None:
                if lpstr.text == "Slide Titles":
                    count_variant = variants[idx + 1] if idx + 1 < len(variants) else ET.SubElement(vector, f"{{{VT_NS}}}variant")
                    i4 = count_variant.find("vt:i4", NAMESPACES)
                    if i4 is None:
                        i4 = ET.SubElement(count_variant, f"{{{VT_NS}}}i4")
                    i4.text = str(slide_count)
                    updated = True
                    break
                else:
                    # add the count following this name to prefix total
                    if idx + 1 < len(variants):
                        count_variant = variants[idx + 1]
                        count_val = count_variant.find("vt:i4", NAMESPACES)
                        if count_val is not None and count_val.text:
                            try:
                                prefix_total += int(count_val.text)
                            except ValueError:
                                pass
            idx += 1

        if not updated:
            variant_title = ET.SubElement(vector, f"{{{VT_NS}}}variant")
            lpstr = ET.SubElement(variant_title, f"{{{VT_NS}}}lpstr")
            lpstr.text = "Slide Titles"
            variant_count = ET.SubElement(vector, f"{{{VT_NS}}}variant")
            i4 = ET.SubElement(variant_count, f"{{{VT_NS}}}i4")
            i4.text = str(slide_count)

        vector.set("size", str(len(vector.findall("vt:variant", NAMESPACES))))
        return prefix_total

    def _set_titles_vector(self, titles: List[str], prefix_len: int):
        titles_elem = self.root.find("app:TitlesOfParts", NAMESPACES)
        if titles_elem is None:
            titles_elem = ET.SubElement(self.root, f"{{{APP_NS}}}TitlesOfParts")

        vector = titles_elem.find("vt:vector", NAMESPACES)
        if vector is None:
            vector = ET.SubElement(titles_elem, f"{{{VT_NS}}}vector", baseType="lpstr", size="0")
        entries = [elm.text or "" for elm in vector.findall("vt:lpstr", NAMESPACES)]

        # ensure we keep existing prefix entries (fonts/themes/etc.)
        prefix_entries = entries[:prefix_len]
        while len(prefix_entries) < prefix_len:
            prefix_entries.append("Item")

        new_entries = prefix_entries + [(title or "Slide") for title in titles]

        # rebuild vector children
        for child in list(vector):
            vector.remove(child)
        for text in new_entries:
            ET.SubElement(vector, f"{{{VT_NS}}}lpstr").text = text

        vector.set("size", str(len(new_entries)))

class RelationshipsDoc:
    def __init__(self, root_dir: str, rel_path: str):
        self.path = os.path.join(root_dir, rel_path)
        self.root_dir = root_dir
        if os.path.exists(self.path):
            self.tree = ET.parse(self.path)
            self.root = self.tree.getroot()
        else:
            os.makedirs(os.path.dirname(self.path), exist_ok=True)
            self.root = ET.Element("Relationships", {"xmlns": REL_NS})
            self.tree = ET.ElementTree(self.root)
        self._next_id = self._compute_next_id()

    def _compute_next_id(self) -> int:
        max_id = 0
        for rel in self.root.findall("rel:Relationship", NAMESPACES):
            rid = rel.attrib.get("Id", "")
            if rid.startswith("rId"):
                try:
                    max_id = max(max_id, int(rid[3:]))
                except ValueError:
                    continue
        return max_id + 1

    def add_relationship(self, rel_type: str, target: str, is_external: bool = False) -> str:
        r_id = f"rId{self._next_id}"
        self._next_id += 1
        attrs = {"Id": r_id, "Type": rel_type, "Target": target}
        if is_external:
            attrs["TargetMode"] = "External"
        ET.SubElement(self.root, f"{{{REL_NS}}}Relationship", attrs)
        return r_id

    def get(self, r_id: str) -> Optional[ET.Element]:
        for rel in self.root.findall("rel:Relationship", NAMESPACES):
            if rel.attrib.get("Id") == r_id:
                return rel
        return None

    def save(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        self.tree.write(self.path, xml_declaration=True, encoding="utf-8")

    def find_relationship(self, rel_type: str, target: str, is_external: bool = False) -> Optional[str]:
        for rel in self.root.findall("rel:Relationship", NAMESPACES):
            if rel.attrib.get("Type") != rel_type:
                continue
            if rel.attrib.get("Target") != target:
                continue
            target_mode = rel.attrib.get("TargetMode") == "External"
            if target_mode == is_external:
                return rel.attrib.get("Id")
        return None


class PresentationDoc:
    def __init__(self, root_dir: str):
        self.path = os.path.join(root_dir, "ppt/presentation.xml")
        self.tree = ET.parse(self.path)
        self.root = self.tree.getroot()
        self.sld_master_lst = self.root.find("p:sldMasterIdLst", NAMESPACES)
        if self.sld_master_lst is None:
            self.sld_master_lst = ET.SubElement(self.root, f"{{{P_NS}}}sldMasterIdLst")
        self.sld_id_lst = self.root.find("p:sldIdLst", NAMESPACES)
        if self.sld_id_lst is None:
            self.sld_id_lst = ET.SubElement(self.root, f"{{{P_NS}}}sldIdLst")
        self._next_slide_id = self._compute_next_slide_id()
        self._next_master_id = self._compute_next_master_id()

    def _compute_next_slide_id(self) -> int:
        existing_ids = [
            int(node.attrib["id"]) for node in self.sld_id_lst.findall("p:sldId", NAMESPACES)
        ]
        return max([255] + existing_ids) + 1

    def append_slide(self, r_id: str):
        attrs = {"id": str(self._next_slide_id), f"{{{R_NS}}}id": r_id}
        ET.SubElement(self.sld_id_lst, f"{{{P_NS}}}sldId", attrs)
        self._next_slide_id += 1

    def append_slide_master(self, r_id: str):
        if self._has_master(r_id):
            return
        attrs = {"id": str(self._next_master_id), f"{{{R_NS}}}id": r_id}
        ET.SubElement(self.sld_master_lst, f"{{{P_NS}}}sldMasterId", attrs)
        self._next_master_id += 1

    def iter_slide_rel_ids(self):
        for node in self.sld_id_lst.findall("p:sldId", NAMESPACES):
            rid = node.attrib.get(f"{{{R_NS}}}id")
            if rid:
                yield rid

    def _compute_next_master_id(self) -> int:
        existing_ids = []
        for node in self.sld_master_lst.findall("p:sldMasterId", NAMESPACES):
            value = node.attrib.get("id")
            if value is None:
                continue
            try:
                existing_ids.append(int(value))
            except ValueError:
                continue
        base = 2147483648
        return max([base] + existing_ids) + 1

    def _has_master(self, r_id: str) -> bool:
        for node in self.sld_master_lst.findall("p:sldMasterId", NAMESPACES):
            if node.attrib.get(f"{{{R_NS}}}id") == r_id:
                return True
        return False

    def save(self):
        self.tree.write(self.path, xml_declaration=True, encoding="utf-8")


class NameRegistry:
    PATTERN = re.compile(r"(.*?)(\d+)(\.[^.]+)$")

    def __init__(self, root_dir: str):
        self.root_dir = root_dir
        self._counters: Dict[Tuple[str, str, str], int] = defaultdict(int)
        self._existing: set[str] = set()
        for dirpath, _, filenames in os.walk(root_dir):
            for filename in filenames:
                rel_path = os.path.relpath(os.path.join(dirpath, filename), root_dir)
                rel_path = rel_path.replace(os.sep, "/")
                self._existing.add(rel_path)
                self._register(rel_path)

    def _register(self, rel_path: str):
        rel_path = rel_path.replace("\\", "/")
        dirpath, filename = posixpath.split(rel_path)
        match = self.PATTERN.match(filename)
        if match:
            key = (dirpath, match.group(1), match.group(3))
            self._counters[key] = max(self._counters[key], int(match.group(2)))

    def register(self, rel_path: str):
        rel_path = rel_path.replace("\\", "/")
        self._existing.add(rel_path)
        dirpath, filename = posixpath.split(rel_path)
        match = self.PATTERN.match(filename)
        if match:
            key = (dirpath, match.group(1), match.group(3))
            self._counters[key] = max(self._counters[key], int(match.group(2)))

    def allocate(self, rel_path: str) -> str:
        rel_path = rel_path.replace("\\", "/")
        dirpath, filename = posixpath.split(rel_path)
        match = self.PATTERN.match(filename)
        if match:
            prefix, _, suffix = match.groups()
            key = (dirpath, prefix, suffix)
            next_idx = self._counters[key] + 1
            while True:
                candidate = posixpath.join(dirpath, f"{prefix}{next_idx}{suffix}").lstrip("./")
                if candidate not in self._existing:
                    break
                next_idx += 1
            self._counters[key] = next_idx
            self._existing.add(candidate)
            return candidate

        base, ext = posixpath.splitext(filename)
        candidate = posixpath.join(dirpath, filename).lstrip("./")
        counter = 1
        while candidate in self._existing:
            candidate = posixpath.join(dirpath, f"{base}_{counter}{ext}").lstrip("./")
            counter += 1
        self._existing.add(candidate)
        return candidate


class PackageMerger:
    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self.dest_ct = ContentTypesDoc(base_dir)
        self.dest_pres = PresentationDoc(base_dir)
        self.dest_pres_rels = RelationshipsDoc(base_dir, "ppt/_rels/presentation.xml.rels")
        self.app_props = AppPropertiesDoc(base_dir)
        self.registry = NameRegistry(base_dir)

    def append_package(self, src_dir: str):
        src_ct = ContentTypesDoc(src_dir)
        src_pres = PresentationDoc(src_dir)
        src_pres_rels = RelationshipsDoc(src_dir, "ppt/_rels/presentation.xml.rels")
        mapping: Dict[str, str] = {}

        for rel_id in src_pres.iter_slide_rel_ids():
            rel = src_pres_rels.get(rel_id)
            if rel is None:
                continue
            if rel.attrib.get("TargetMode") == "External":
                continue
            target = rel.attrib.get("Target")
            if not target:
                continue
            slide_path = self._resolve_target("ppt/presentation.xml", target)
            new_slide_path = self._copy_part(src_dir, slide_path, mapping, src_ct)
            relative_target = self._make_relative("ppt/presentation.xml", new_slide_path)
            new_rid = self.dest_pres_rels.add_relationship(SLIDE_REL_TYPE, relative_target)
            self.dest_pres.append_slide(new_rid)

        self._strip_change_tracking()
        self.dest_pres.save()
        self.dest_pres_rels.save()
        self.dest_ct.save()
        slide_titles = self._collect_slide_titles()
        self.app_props.apply_slide_titles(slide_titles)

    def finalize(self):
        self.dest_pres.save()
        self.dest_pres_rels.save()
        self.dest_ct.save()

    def _copy_part(
        self,
        src_dir: str,
        part_path: str,
        mapping: Dict[str, str],
        src_ct: ContentTypesDoc,
    ) -> str:
        part_path = _normalize(part_path)
        if part_path in mapping:
            return mapping[part_path]

        src_abs = os.path.join(src_dir, part_path)
        if not os.path.exists(src_abs):
            raise FileNotFoundError(part_path)

        new_rel_path = self.registry.allocate(part_path)
        dest_abs = os.path.join(self.base_dir, new_rel_path)
        os.makedirs(os.path.dirname(dest_abs), exist_ok=True)
        shutil.copy2(src_abs, dest_abs)
        self.registry.register(new_rel_path)

        c_type, is_override, extension = src_ct.get_info(part_path)
        if is_override:
            self.dest_ct.ensure_override("/" + new_rel_path, c_type)
        elif extension:
            self.dest_ct.ensure_default(extension, c_type)

        mapping[part_path] = new_rel_path
        self._copy_relationships(src_dir, part_path, new_rel_path, mapping, src_ct)
        self._maybe_register_slide_master(c_type, new_rel_path)
        return new_rel_path

    def _copy_relationships(
        self,
        src_dir: str,
        source_part: str,
        dest_part: str,
        mapping: Dict[str, str],
        src_ct: ContentTypesDoc,
    ):
        rels_rel_path = _rels_path_for_part(source_part)
        src_rels_abs = os.path.join(src_dir, rels_rel_path)
        if not os.path.exists(src_rels_abs):
            return

        tree = ET.parse(src_rels_abs)
        root = tree.getroot()
        for rel in root.findall("rel:Relationship", NAMESPACES):
            if rel.attrib.get("TargetMode") == "External":
                continue
            target = rel.attrib.get("Target")
            if not target:
                continue
            resolved_target = self._resolve_target(source_part, target)
            new_target_path = self._copy_part(src_dir, resolved_target, mapping, src_ct)
            rel.attrib["Target"] = self._make_relative(dest_part, new_target_path)

        dest_rels_path = os.path.join(self.base_dir, _rels_path_for_part(dest_part))
        os.makedirs(os.path.dirname(dest_rels_path), exist_ok=True)
        tree.write(dest_rels_path, xml_declaration=True, encoding="utf-8")

    @staticmethod
    def _resolve_target(origin_part: str, target: str) -> str:
        if target.startswith("/"):
            return _normalize(target)
        origin_dir = posixpath.dirname(origin_part)
        combined = posixpath.normpath(posixpath.join(origin_dir, target))
        return _normalize(combined)

    @staticmethod
    def _make_relative(from_part: str, to_part: str) -> str:
        from_dir = posixpath.dirname(from_part) or "."
        rel_path = posixpath.relpath(to_part, from_dir)
        return rel_path

    def _maybe_register_slide_master(self, content_type: str, dest_part: str):
        if content_type != SLIDE_MASTER_CONTENT_TYPE:
            return
        relative_target = self._make_relative("ppt/presentation.xml", dest_part)
        rid = self.dest_pres_rels.find_relationship(SLIDE_MASTER_REL_TYPE, relative_target)
        if rid is None:
            rid = self.dest_pres_rels.add_relationship(SLIDE_MASTER_REL_TYPE, relative_target)
        self.dest_pres.append_slide_master(rid)

    def _slide_targets_in_order(self) -> List[str]:
        rel_lookup = {}
        for rel in self.dest_pres_rels.root.findall("rel:Relationship", NAMESPACES):
            target = rel.attrib.get("Target")
            rid = rel.attrib.get("Id")
            if not target or not rid:
                continue
            if rel.attrib.get("TargetMode") == "External":
                continue
            rel_lookup[rid] = self._resolve_target("ppt/presentation.xml", target)

        targets: List[str] = []
        for sld_id in self.dest_pres.sld_id_lst.findall("p:sldId", NAMESPACES):
            rid = sld_id.attrib.get(f"{{{R_NS}}}id")
            if rid and rid in rel_lookup:
                targets.append(rel_lookup[rid])
        return targets

    def _collect_slide_titles(self) -> List[str]:
        titles: List[str] = []
        for idx, rel_path in enumerate(self._slide_targets_in_order(), start=1):
            abs_path = os.path.join(self.base_dir, rel_path)
            try:
                tree = ET.parse(abs_path)
                c_sld = tree.getroot().find("p:cSld", NAMESPACES)
                name = c_sld.get("name") if c_sld is not None else None
            except Exception:
                name = None
            titles.append(name or f"Slide {idx}")
        return titles

    def _strip_change_tracking(self):
        removal_reltypes = {
            "http://schemas.microsoft.com/office/2016/11/relationships/changesInfo",
            "http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo",
        }
        removed_targets: list[str] = []
        rels_root = self.dest_pres_rels.root
        for rel in list(rels_root):
            reltype = rel.attrib.get("Type")
            if reltype in removal_reltypes:
                target = rel.attrib.get("Target")
                if target:
                    removed_targets.append(target)
                rels_root.remove(rel)

        if removed_targets:
            self.dest_pres_rels.save()
            for target in removed_targets:
                part_path = posixpath.normpath(posixpath.join("ppt", target))
                abs_path = os.path.join(self.base_dir, part_path)
                if os.path.isdir(abs_path):
                    shutil.rmtree(abs_path, ignore_errors=True)
                elif os.path.exists(abs_path):
                    os.remove(abs_path)

                rels_path = os.path.join(
                    self.base_dir,
                    posixpath.dirname(part_path),
                    "_rels",
                    f"{posixpath.basename(part_path)}.rels",
                )
                if os.path.exists(rels_path):
                    os.remove(rels_path)

                self.dest_ct.remove_part(part_path)


def _rels_path_for_part(part_path: str) -> str:
    folder = posixpath.dirname(part_path)
    name = posixpath.basename(part_path)
    return posixpath.join(folder, "_rels", f"{name}.rels")


def _normalize(path: str) -> str:
    path = path.lstrip("./")
    while path.startswith("/"):
        path = path[1:]
    return posixpath.normpath(path)


def _ensure_partname(partname: str) -> str:
    return partname if partname.startswith("/") else f"/{partname}"


def _extract_pptx(src_file: str, dest_dir: str):
    os.makedirs(dest_dir, exist_ok=True)
    with zipfile.ZipFile(src_file, "r") as archive:
        archive.extractall(dest_dir)


def _zip_directory(source_dir: str, dest_file: str):
    with zipfile.ZipFile(dest_file, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for root, _, files in os.walk(source_dir):
            for file in files:
                abs_path = os.path.join(root, file)
                rel_path = os.path.relpath(abs_path, source_dir)
                archive.write(abs_path, rel_path)