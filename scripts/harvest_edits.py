"""Keep people's PowerPoint edits when a generated deck is rebuilt. Any OS (python-pptx).

A deck built from a spec gets hand-edited - a colleague rewords a slide, adds one, deletes one, moves one. The next
rebuild from the spec would silently erase all of that. This script keeps it, in a plain file format that
another deck builder can share (a PowerShell builder uses the same files), so the tools can take over each other's decks:

    hand-edits/last-build.json    what the last build wrote: each slide's key, fingerprint and texts
    hand-edits/hand-edits.json    one OVERRIDE per changed slide: edit / add / delete / move, enabled or not
    hand-edits/store-*.pptx       the edited deck, frozen; an override points into it

    python scripts/harvest_edits.py record deck.pptx                 # 1. after every build
    python scripts/harvest_edits.py harvest deck.pptx                # 2. before rebuilding: collect the edits
    #   rebuild: build_deck.py spec.json --out new.pptx
    python scripts/harvest_edits.py apply new.pptx --out deck.pptx   # 3. put them back (and record)
    python scripts/harvest_edits.py list | enable KEY | disable KEY | drop KEY
    python scripts/harvest_edits.py adopt --edited edited.pptx --base built.pptx   # a deck edited before step 1

The folder is hand-edits/ beside the deck (--dir to choose). A slide's KEY is its stable id, <p:cSld name> (the
spec's `id`); a slide without one gets a key from its first three texts. An edited slide is copied back XML-exactly
with its pictures and charts; a slide a person added goes after the slide it followed; a deleted one stays deleted.

Two outcomes are reported rather than guessed at:
  CONFLICT  the spec changed a slide after it was hand-edited: the hand edit is kept (the newer intent), merge the
            spec change into it or drop the override.
  ORPHAN    an override whose slide (or anchor) is gone and no unique similar slide (text similarity >= 0.80) takes
            it: apply stops (exit 1), because skipping it would lose the edit. --allow-orphans applies the rest.

The fingerprint ignores what a plain PowerPoint save changes (the top and height of "resize shape to fit text"
boxes, empty runs), so a re-save is not an edit. The page number is left out of it - a shape named
PageNumber (this skill's builder) or text matching --footer-pattern.
A deck stamped with a kPptBuildId custom property (by a builder that records one) is refused when the id is not the
recorded one.
`manifest` and `restore` are the old names of `record` and `apply`.
"""
import argparse
import copy
import datetime
import difflib
import hashlib
import io
import json
import os
import re
import shutil

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import PartFactory, _Relationship

from kShared import ToolInputException, ToolReportableException, kRun, kS, kToolException

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"a": A, "p": P, "r": R}
FOOTER_SHAPE = "PageNumber"   # the builder's page number: never part of a slide's content
REKEY_MIN_RATIO = 0.80        # text similarity needed to re-attach an override whose key is gone
MANIFEST_VERSION = 1
BUILD_ID_PROPERTY = "kPptBuildId"


class kSlideFingerprint:
    """Slide keys, texts and content fingerprints (the recipe every tool sharing the hand-edits/ format uses)."""

    def __init__(self, FooterPattern=""):
        try:
            self.Footer = re.compile(FooterPattern) if FooterPattern else None
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.__init__")

    @staticmethod
    def Walk(Shapes):
        """Every shape, descending into groups."""
        if kS.ErrorMode:
            return []
        try:
            Out = []
            for Shape in Shapes:
                if Shape.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
                    Out += kSlideFingerprint.Walk(Shape.shapes)
                else:
                    Out.append(Shape)
            return Out
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Walk")
            return []

    def IsFooter(self, Shape, Text):
        """The page-number footer: the builder's PageNumber shape, or text matching the footer pattern."""
        if kS.ErrorMode:
            return False
        try:
            return Shape.name == FOOTER_SHAPE or (self.Footer is not None and self.Footer.match(Text) is not None)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.IsFooter")
            return False

    def Texts(self, Slide):
        """The slide's visible texts in shape order, without the footer."""
        if kS.ErrorMode:
            return []
        try:
            Out = []
            for Shape in kSlideFingerprint.Walk(Slide.shapes):
                if Shape.has_text_frame:
                    Text = Shape.text_frame.text.strip()
                    if Text and not self.IsFooter(Shape, Text):
                        Out.append(Text)
            return Out
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Texts")
            return []

    @staticmethod
    def Slug(Text):
        """A key from text: lower case, runs of anything but a-z0-9 to '-', at most 64 characters."""
        if kS.ErrorMode:
            return "slide"
        try:
            Slug = re.sub(r"[^a-z0-9]+", "-", Text.lower()).strip("-")
            return Slug[:64].strip("-") or "slide"
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Slug")
            return "slide"

    def Keys(self, Slides):
        """Each slide's key: its <p:cSld name>, else the slug of its first three texts; repeats get -2, -3."""
        if kS.ErrorMode:
            return []
        try:
            Keys, Seen = [], {}
            for Slide in Slides:
                Base = kSlideFingerprint.Key(Slide) or kSlideFingerprint.Slug(" ".join(self.Texts(Slide)[:3]))
                Seen[Base] = Seen.get(Base, 0) + 1
                Keys.append(Base if Seen[Base] == 1 else f"{Base}-{Seen[Base]}")
            return Keys
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Keys")
            return []

    @staticmethod
    def Key(Slide):
        """The key stored in the slide (<p:cSld name>), or None."""
        if kS.ErrorMode:
            return None
        try:
            return Slide._element.find("p:cSld", NS).get("name") or None
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Key")
            return None

    @staticmethod
    def SetKey(Slide, Key):
        """Write Key into the slide (<p:cSld name>), which PowerPoint keeps through edits, moves and saves."""
        if kS.ErrorMode:
            return
        try:
            Slide._element.find("p:cSld", NS).set("name", Key)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.SetKey")
            return

    @staticmethod
    def NotesText(Slide):
        """The speaker notes, or ""."""
        if kS.ErrorMode:
            return ""
        try:
            return Slide.notes_slide.notes_text_frame.text if Slide.has_notes_slide else ""
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.NotesText")
            return ""

    @staticmethod
    def Colours(Element):
        """The colour values inside a fill or line element, in document order."""
        if kS.ErrorMode:
            return ""
        try:
            if Element is None:
                return ""
            Out = []
            for Child in Element.iter():
                Tag = etree.QName(Child).localname
                if Tag in ("srgbClr", "schemeClr", "prstClr", "sysClr"):
                    Out.append(f"{Tag}:{Child.get('val') or Child.get('lastClr')}")
                elif Tag in ("noFill", "gradFill", "pattFill", "blipFill"):
                    Out.append(Tag)
            return ",".join(Out)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Colours")
            return ""

    @staticmethod
    def Paragraph(Para):
        """A paragraph's text grouped by run formatting (PowerPoint may split runs on save)."""
        if kS.ErrorMode:
            return ""
        try:
            PPr = Para.find("a:pPr", NS)
            Align = PPr.get("algn") if PPr is not None else None
            Chunks = []
            for Run in Para:
                Tag = etree.QName(Run).localname
                if Tag not in ("r", "fld", "br"):
                    continue
                if Tag == "br":
                    Fmt, Text = "br", "\n"
                else:
                    RPr, Fmt = Run.find("a:rPr", NS), "none"
                    if RPr is not None:
                        Latin = RPr.find("a:latin", NS)
                        Fmt = "/".join(str(X) for X in (RPr.get("sz"), RPr.get("b"), RPr.get("i"), RPr.get("u"),
                                                        kSlideFingerprint.Colours(RPr.find("a:solidFill", NS)),
                                                        Latin.get("typeface") if Latin is not None else ""))
                    T = Run.find("a:t", NS)
                    Text = (T.text or "") if T is not None else ""
                    if not Text:
                        continue  # PowerPoint drops empty runs on save (measured)
                if Chunks and Chunks[-1][0] == Fmt:
                    Chunks[-1][1] += Text
                else:
                    Chunks.append([Fmt, Text])
            return f"{Align}[" + "".join(f"{{{F}}}{T}" for F, T in Chunks) + "]"
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Paragraph")
            return ""

    def Shape(self, Shape):
        """One shape's signature."""
        if kS.ErrorMode:
            return ""
        try:
            El = Shape._element
            Parts = [etree.QName(El).localname]
            CNv = El.find(".//p:cNvPr", NS)
            Parts.append("hidden" if CNv is not None and CNv.get("hidden") == "1" else "")
            Parts += [str(Shape.left), str(Shape.width)]
            Body = El.find(".//p:txBody/a:bodyPr", NS)
            Body = El.find(".//a:bodyPr", NS) if Body is None else Body
            AutoFit = Shape.has_text_frame and Body is not None and Body.find("a:spAutoFit", NS) is not None
            if not AutoFit:  # PowerPoint recomputes top/height of "resize shape to fit text" boxes on save
                Parts += [str(Shape.top), str(Shape.height)]
            SpPr = El.find("p:spPr", NS)
            if SpPr is not None:
                Parts.append(kSlideFingerprint.Colours(SpPr.find("a:solidFill", NS)) or
                             kSlideFingerprint.Colours(SpPr.find("a:gradFill", NS)))
                Parts.append(kSlideFingerprint.Colours(SpPr.find("a:ln", NS)))
                Geom = SpPr.find("a:prstGeom", NS)
                Parts.append(Geom.get("prst") if Geom is not None else "")
            if Shape.has_text_frame:
                if self.IsFooter(Shape, Shape.text_frame.text.strip()):
                    Parts.append("FOOTER")
                else:
                    Parts += [kSlideFingerprint.Paragraph(Para) for Para in El.findall(".//a:p", NS)]
            if Shape.shape_type == 13:  # PICTURE
                Parts.append(hashlib.sha1(Shape.image.blob).hexdigest())
            return "|".join(Parts)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Shape")
            return ""

    def Fingerprint(self, Slide):
        """Hash of everything a person can change on a slide, and nothing a PowerPoint save drifts."""
        if kS.ErrorMode:
            return ""
        try:
            Rows = [self.Shape(Shape) for Shape in kSlideFingerprint.Walk(Slide.shapes)]
            Rows.append(f"show={Slide._element.get('show')}")
            Rows.append("bg=" + kSlideFingerprint.Colours(Slide._element.find("p:cSld/p:bg", NS)))
            Rows.append("notes=" + kSlideFingerprint.NotesText(Slide).strip())
            return hashlib.sha1("\n".join(Rows).encode("utf-8")).hexdigest()[:16]
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideFingerprint.Fingerprint")
            return ""


class kSlideCopier:
    """Copies, moves and deletes slides between python-pptx presentations."""

    @staticmethod
    def CopyPart(Part, Package, Done):
        """Copy a part (chart, embedded workbook, diagram ...) and everything it relates to."""
        if kS.ErrorMode:
            return None
        try:
            if Part in Done:
                return Done[Part]
            Extension = os.path.splitext(Part.partname)[1]
            Base = os.path.dirname(Part.partname)
            Stem = "".join(C for C in os.path.basename(Part.partname)[:-len(Extension)] if not C.isdigit())
            PartName = Package.next_partname(f"{Base}/{Stem}%d{Extension}")
            New = PartFactory(PartName, Part.content_type, Package, Part.blob)
            Done[Part] = New
            for RId, Rel in Part.rels.items():
                Target = Rel.target_ref if Rel.is_external else kSlideCopier.CopyPart(Rel.target_part, Package, Done)
                New.rels._rels[RId] = _Relationship(New.rels._base_uri, RId, Rel.reltype,
                                                    "External" if Rel.is_external else "Internal", Target)
            New.rels.__dict__.pop("_rels_by_reltype", None)
            return New
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kSlideCopier.CopyPart({Part.partname})")
            return None

    @staticmethod
    def CopySlide(Source, Deck, Position=None):
        """Append a copy of Source (from another presentation) to Deck, keeping its rIds."""
        if kS.ErrorMode:
            return None
        try:
            Layout = next((Candidate for Candidate in Deck.slide_layouts
                           if Candidate.name == Source.slide_layout.name), Deck.slide_layouts[0])
            New = Deck.slides.add_slide(Layout)
            for Placeholder in list(New.placeholders):  # the layout's empty placeholders; the copy brings its own
                Placeholder._element.getparent().remove(Placeholder._element)
            Package, Done = Deck.part.package, {}
            for RId, Rel in Source.part.rels.items():
                if Rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                    continue
                if Rel.is_external:
                    Target = Rel.target_ref
                elif Rel.reltype == RT.IMAGE:
                    Target, _ = New.part.get_or_add_image_part(io.BytesIO(Rel.target_part.blob))
                else:
                    Target = kSlideCopier.CopyPart(Rel.target_part, Package, Done)
                New.part.rels._rels[RId] = _Relationship(New.part.rels._base_uri, RId, Rel.reltype,
                                                         "External" if Rel.is_external else "Internal", Target)
            New.part.rels.__dict__.pop("_rels_by_reltype", None)
            # replace the whole slide element content (cSld incl. name, transitions, timing) XML-exactly
            Element = New._element
            for Child in list(Element):
                Element.remove(Child)
            for Child in Source._element:
                Element.append(copy.deepcopy(Child))
            New.__dict__.pop("shapes", None)  # drop python-pptx's cached shape proxy for the old tree
            Notes = kSlideFingerprint.NotesText(Source)
            if Source.has_notes_slide and Notes:
                New.notes_slide.notes_text_frame.text = Notes
            if Position is not None:
                kSlideCopier.MoveSlide(Deck, len(Deck.slides) - 1, Position)
            return New
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideCopier.CopySlide")
            return None

    @staticmethod
    def MoveSlide(Deck, Old, New):
        """Move the slide at index Old to index New."""
        if kS.ErrorMode:
            return None
        try:
            List = Deck.slides._sldIdLst
            Item = list(List)[Old]
            List.remove(Item)
            List.insert(New, Item)
            return None
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideCopier.MoveSlide")
            return None

    @staticmethod
    def DeleteSlide(Deck, Index):
        """Remove the slide at Index and renumber the slide parts."""
        if kS.ErrorMode:
            return None
        try:
            List = Deck.slides._sldIdLst
            Item = list(List)[Index]
            Deck.part.drop_rel(Item.get(f"{{{R}}}id"))
            List.remove(Item)
            # renumber slide parts, or the next add_slide reuses slideN.xml and the zip gets duplicate entries
            Deck.part.rename_slide_parts([Sld.get(f"{{{R}}}id") for Sld in List])
            return None
        except Exception as e:
            kS.GlobalErrorHandler(e, "kSlideCopier.DeleteSlide")
            return None


class kBlockReader:
    """Reads a file in 1 MB blocks."""

    def __init__(self, Fh):
        try:
            self.Fh = Fh
        except Exception as e:
            kS.GlobalErrorHandler(e, "kBlockReader.__init__")

    def Read(self):
        """The next block (b"" at the end)."""
        if kS.ErrorMode:
            return b""
        try:
            return self.Fh.read(1 << 20)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kBlockReader.Read")
            return b""


class kHandEditStore:
    """The hand-edit folder: last-build.json, hand-edits.json (with a backup before each write) and the stores."""

    def __init__(self, Dir, FooterPattern="", AllowOrphans=False):
        try:
            self.Dir = Dir
            self.OverridesPath = os.path.join(Dir, "hand-edits.json")
            self.ManifestPath = os.path.join(Dir, "last-build.json")
            self.Fp = kSlideFingerprint(FooterPattern)
            self.AllowOrphans = AllowOrphans
            self.Data = kHandEditStore.ReadJson(self.OverridesPath) or {"version": MANIFEST_VERSION, "overrides": []}
            self.Manifest = kHandEditStore.ReadJson(self.ManifestPath)
            self.Outcome = {"harvested": [], "applied": [], "conflicts": [], "orphans": [], "rekeyed": []}
            self.Stores = {}
            self.Generated = {}
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.__init__")

    @staticmethod
    def ReadJson(Path):
        """The JSON at Path, or None when there is no file."""
        if kS.ErrorMode:
            return None
        try:
            if not os.path.isfile(Path):
                return None
            with open(Path, encoding="utf-8") as Fh:
                return json.load(Fh)
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kHandEditStore.ReadJson({Path})")
            return None

    @staticmethod
    def WriteJson(Path, Value):
        """Write Value in the format's byte layout (UTF-8, not ASCII-escaped, indent 1), through a temp file."""
        if kS.ErrorMode:
            return
        try:
            os.makedirs(os.path.dirname(Path), exist_ok=True)
            with open(Path + ".tmp", "w", encoding="utf-8") as Fh:
                json.dump(Value, Fh, ensure_ascii=False, indent=1)
            os.replace(Path + ".tmp", Path)
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kHandEditStore.WriteJson({Path})")
            return

    def SaveOverrides(self):
        """Write hand-edits.json, keeping the previous one as hand-edits.json.bak."""
        if kS.ErrorMode:
            return
        try:
            if os.path.isfile(self.OverridesPath):
                shutil.copy2(self.OverridesPath, self.OverridesPath + ".bak")
            kHandEditStore.WriteJson(self.OverridesPath, self.Data)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.SaveOverrides")
            return

    def Freeze(self, Source, Label=""):
        """Copy Source into the folder as store-<stamp>[-label].pptx; returns the file name."""
        if kS.ErrorMode:
            return ""
        try:
            os.makedirs(self.Dir, exist_ok=True)
            Stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
            Name = f"store-{Stamp}{'-' + Label if Label else ''}.pptx"
            shutil.copy2(Source, os.path.join(self.Dir, Name))
            return Name
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Freeze")
            return ""

    def Store(self, Name):
        """A frozen store deck, opened once."""
        if kS.ErrorMode:
            return None
        try:
            if Name not in self.Stores:
                Path = os.path.join(self.Dir, Name)
                if not os.path.isfile(Path):
                    raise ToolReportableException(f"override store {Path} is missing - restore it from backup, or "
                                                  "drop the overrides that point into it")
                self.Stores[Name] = Presentation(Path)
            return self.Stores[Name]
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Store")
            return None

    def Find(self, Key):
        """The override with Key, or None."""
        if kS.ErrorMode:
            return None
        try:
            return next((Ov for Ov in self.Data["overrides"] if Ov["key"] == Key), None)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Find")
            return None

    def Upsert(self, Ov):
        """Add an override, or merge it into the one with its key (an edited hand-added slide stays an add)."""
        if kS.ErrorMode:
            return
        try:
            Old = self.Find(Ov["key"])
            if Old is None:
                self.Data["overrides"].append(Ov)
                return
            if Old["kind"] == "add" and Ov["kind"] == "edit":
                Ov["kind"] = "add"
                Ov.setdefault("after", Old.get("after"))
                Ov.setdefault("after_texts", Old.get("after_texts"))
            if Ov["kind"] == "move" and Old["kind"] in ("edit", "add"):
                Old["after"], Old["after_texts"] = Ov["after"], Ov["after_texts"]
                return
            if Ov["kind"] == "edit" and Old.get("after") and "after" not in Ov:
                Ov["after"], Ov["after_texts"] = Old["after"], Old.get("after_texts")
            Ov["base_fp"] = Old.get("base_fp", Ov.get("base_fp"))
            self.Data["overrides"][self.Data["overrides"].index(Old)] = Ov
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Upsert")
            return

    def SetEnabled(self, Key, On):
        """enable / disable: the override stays recorded either way."""
        if kS.ErrorMode:
            return
        try:
            Ov = self.Find(Key)
            if Ov is None:
                raise ToolInputException(f"no override with key {Key!r} (see: harvest_edits.py list)")
            Ov["enabled"] = On
            self.SaveOverrides()
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.SetEnabled")
            return

    def Drop(self, Key):
        """Remove an override for good (the store deck stays)."""
        if kS.ErrorMode:
            return
        try:
            Ov = self.Find(Key)
            if Ov is None:
                raise ToolInputException(f"no override with key {Key!r} (see: harvest_edits.py list)")
            self.Data["overrides"].remove(Ov)
            self.SaveOverrides()
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Drop")
            return

    @staticmethod
    def FileSha256(Path):
        """The SHA-256 of a file."""
        if kS.ErrorMode:
            return ""
        try:
            Hash = hashlib.sha256()
            with open(Path, "rb") as Fh:
                for Block in iter(kBlockReader(Fh).Read, b""):
                    Hash.update(Block)
            return Hash.hexdigest()
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.FileSha256")
            return ""

    @staticmethod
    def BuildId(Deck):
        """The kPptBuildId custom document property a recording builder stamps, or ""."""
        if kS.ErrorMode:
            return ""
        try:
            for Part in Deck.part.package.iter_parts():
                if str(Part.partname) == "/docProps/custom.xml":
                    for Prop in etree.fromstring(Part.blob):
                        if Prop.get("name") == BUILD_ID_PROPERTY and len(Prop):
                            return Prop[0].text or ""
            return ""
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.BuildId")
            return ""

    def Report(self):
        """Print what was applied, re-keyed, in conflict and orphaned."""
        if kS.ErrorMode:
            return
        try:
            Out = self.Outcome
            Active = len([Ov for Ov in self.Data["overrides"] if Ov.get("enabled", True)])
            print(f"HAND-EDITS: {Active} override(s) active, {len(Out['applied'])} applied")
            for Line in Out["applied"]:
                print(f"  applied   {Line}")
            for Line in Out["rekeyed"]:
                print(f"  re-keyed  {Line}")
            if Out["conflicts"]:
                print("  CONFLICT: the spec changed these slides after they were hand-edited; the hand edit was "
                      "kept - merge the spec change into it in PowerPoint, or drop the override:")
                for Key in Out["conflicts"]:
                    print(f"    {Key}")
            for Line in Out["orphans"]:
                print(f"  ORPHAN (skipped, still recorded)  {Line}")
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditStore.Report")
            return


class kHandEditHarvest:
    """Step 2: record every change in the deck on disk as overrides, before a rebuild overwrites it."""

    def __init__(self, Store):
        try:
            self.S = Store
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditHarvest.__init__")

    def Harvest(self, DeckPath):
        """Harvest DeckPath; returns the number of changes recorded."""
        if kS.ErrorMode:
            return 0
        try:
            S = self.S
            if not os.path.isfile(DeckPath):
                raise ToolInputException(f"deck not found: {DeckPath}")
            if S.Manifest is None:
                Name = S.Freeze(DeckPath, "unmanaged")
                raise ToolReportableException(
                    f"no {S.ManifestPath} yet, so edits cannot be told apart from the spec. The deck is saved as "
                    f"{Name}; to keep its edits run: harvest_edits.py adopt --edited {os.path.join(S.Dir, Name)} "
                    "--base <the build it was edited from>")
            if kHandEditStore.FileSha256(DeckPath) == S.Manifest["file_sha256"]:
                print("HAND-EDITS: the deck is exactly as built - nothing to harvest")
                return 0
            Deck = Presentation(DeckPath)
            Recorded, OnDisk = S.Manifest.get("build_id", ""), kHandEditStore.BuildId(Deck)
            if OnDisk and Recorded != OnDisk:
                raise ToolReportableException(
                    f"the deck carries build id {OnDisk} but {S.ManifestPath} records {Recorded or 'none'}: it was "
                    "written by a build that never recorded, so its differences are spec changes, not hand edits. "
                    "Rebuild and record before harvesting.")
            Changes = self.Changes(Deck)
            if not Changes:
                Name = S.Freeze(DeckPath, "resaved")
                print(f"HAND-EDITS: the deck was re-saved with no slide changes; copy kept as {Name}")
                return 0
            Store = S.Freeze(DeckPath)
            Now = datetime.datetime.now().isoformat(timespec="seconds")
            for Ch in Changes:
                Ch.update({"store": Store, "harvested": Now, "enabled": True})
                if Ch["kind"] == "delete":
                    Old = S.Find(Ch["key"])
                    if Old is not None and Old["kind"] == "add":
                        S.Data["overrides"].remove(Old)  # a hand-added slide was deleted again
                        continue
                    Ch.pop("store")
                if Ch["kind"] == "move":
                    Ch.pop("store")
                S.Upsert(Ch)
                print(f"  {Ch['kind']:<6} {Ch['key']}")
            S.SaveOverrides()
            print(f"HAND-EDITS: harvested {len(Changes)} change(s) into {os.path.join(S.Dir, Store)}")
            return len(Changes)
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kHandEditHarvest.Harvest({DeckPath})")
            return 0

    def Changes(self, Deck):
        """The deck against last-build.json: edit, add, delete and move changes."""
        if kS.ErrorMode:
            return []
        try:
            S, Fp = self.S, self.S.Fp
            Man = {Sl["key"]: Sl for Sl in S.Manifest["slides"]}
            ManOrder = [Sl["key"] for Sl in S.Manifest["slides"]]
            Changes, Seen, Order = [], set(), []
            Stamp = datetime.datetime.now().strftime("%Y%m%d%H%M%S")
            for Idx, Slide in enumerate(Deck.slides, 1):
                Key = kSlideFingerprint.Key(Slide)
                if Key in Man and Key not in Seen:
                    Seen.add(Key)
                    Order.append(Key)
                    if Fp.Fingerprint(Slide) != Man[Key]["fp"]:
                        Changes.append({"key": Key, "kind": "edit", "store_index": Idx,
                                        "base_fp": Man[Key]["gen_fp"], "base_texts": Man[Key]["texts"]})
                    continue
                NewKey = f"hand-{Stamp}-{Idx}"
                Prev = Order[-1] if Order else None
                Changes.append({"key": NewKey, "kind": "add", "store_index": Idx, "after": Prev,
                                "after_texts": Man[Prev]["texts"] if Prev in Man else None,
                                "base_fp": None, "base_texts": Fp.Texts(Slide)})
                Order.append(NewKey)
            for Key in ManOrder:
                if Key not in Seen:
                    Changes.append({"key": Key, "kind": "delete", "base_fp": Man[Key]["gen_fp"],
                                    "base_texts": Man[Key]["texts"]})
            Survivors = [K for K in ManOrder if K in Seen]
            Known = [K for K in Order if K in Man]
            InPlace = set()
            for Op, _, _, J1, J2 in difflib.SequenceMatcher(None, Survivors, Known, autojunk=False).get_opcodes():
                if Op == "equal":
                    InPlace.update(Known[J1:J2])
            for Pos, Key in enumerate(Order):
                if Key in Man and Key not in InPlace:
                    Prev = Order[Pos - 1] if Pos else None
                    After = {"after": Prev, "after_texts": Man[Prev]["texts"] if Prev in Man else None}
                    Ch = next((C for C in Changes if C["key"] == Key), None)
                    if Ch is None:
                        Changes.append(dict(key=Key, kind="move", base_fp=Man[Key]["gen_fp"],
                                            base_texts=Man[Key]["texts"], **After))
                    else:
                        Ch.update(After)
            return Changes
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditHarvest.Changes")
            return []

    def Adopt(self, EditedPath, BasePath):
        """Record the differences between a deck edited before record existed and the build it came from."""
        if kS.ErrorMode:
            return 0
        try:
            S, Fp = self.S, self.S.Fp
            for Path in (EditedPath, BasePath):
                if not os.path.isfile(Path):
                    raise ToolInputException(f"deck not found: {Path}")
            Base, Edited = Presentation(BasePath), Presentation(EditedPath)
            BSlides, ESlides = list(Base.slides), list(Edited.slides)
            BKeys = Fp.Keys(BSlides)
            Tb = [" | ".join(Fp.Texts(Sl)[:2]) for Sl in BSlides]
            Te = [" | ".join(Fp.Texts(Sl)[:2]) for Sl in ESlides]
            Store = S.Freeze(EditedPath, "adopted")
            Now = datetime.datetime.now().isoformat(timespec="seconds")
            Changes, Last = [], None
            for Op, I1, I2, J1, J2 in difflib.SequenceMatcher(None, Tb, Te, autojunk=False).get_opcodes():
                if Op == "equal" or (Op == "replace" and I2 - I1 == J2 - J1):
                    for I, J in zip(range(I1, I2), range(J1, J2)):
                        if Fp.Fingerprint(BSlides[I]) != Fp.Fingerprint(ESlides[J]):
                            Changes.append({"key": BKeys[I], "kind": "edit", "store_index": J + 1,
                                            "base_fp": Fp.Fingerprint(BSlides[I]), "base_texts": Fp.Texts(BSlides[I])})
                        Last = BKeys[I]
                    continue
                for I in range(I1, I2):
                    Changes.append({"key": BKeys[I], "kind": "delete", "base_fp": Fp.Fingerprint(BSlides[I]),
                                    "base_texts": Fp.Texts(BSlides[I])})
                for J in range(J1, J2):
                    Key = f"hand-adopted-{J + 1:03d}"
                    Anchor = BKeys.index(Last) if Last in BKeys else None
                    Changes.append({"key": Key, "kind": "add", "store_index": J + 1, "after": Last,
                                    "after_texts": Fp.Texts(BSlides[Anchor]) if Anchor is not None else None,
                                    "base_fp": None, "base_texts": Fp.Texts(ESlides[J])})
                    Last = Key
            for Ch in Changes:
                Ch.update({"harvested": Now, "enabled": True})
                if Ch["kind"] != "delete":
                    Ch["store"] = Store
                S.Upsert(Ch)
                print(f"  {Ch['kind']:<6} {Ch['key']}  {' | '.join(Ch.get('base_texts') or [])[:70]}")
            S.SaveOverrides()
            print(f"adopted {len(Changes)} change(s) from {EditedPath} (store {Store})")
            return len(Changes)
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditHarvest.Adopt")
            return 0


class kHandEditApply:
    """Steps 3 and 1: key the generated deck, apply the enabled overrides, save, record last-build.json."""

    def __init__(self, Store):
        try:
            self.S = Store
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.__init__")

    def Apply(self, NewPath, Out):
        """Apply the overrides to the rebuilt NewPath, save as Out and record it."""
        if kS.ErrorMode:
            return ""
        try:
            S = self.S
            if not os.path.isfile(NewPath):
                raise ToolInputException(f"deck not found: {NewPath}")
            Deck = Presentation(NewPath)
            Slides = list(Deck.slides)
            Keys = S.Fp.Keys(Slides)
            for Key, Slide in zip(Keys, Slides):
                kSlideFingerprint.SetKey(Slide, Key)
                S.Generated[Key] = {"gen_fp": S.Fp.Fingerprint(Slide), "texts": S.Fp.Texts(Slide)}
            Order, ByKey = list(Keys), dict(zip(Keys, Slides))
            for Ov in [Ov for Ov in S.Data["overrides"] if Ov.get("enabled", True)]:
                self.ApplyOne(Deck, Ov, Order, ByKey)
            if S.Outcome["orphans"] and not S.AllowOrphans:
                raise ToolReportableException(
                    "these hand edits have nowhere to go, so apply stopped instead of dropping them:\n  " +
                    "\n  ".join(S.Outcome["orphans"]) + "\nFix: rename the override's key in hand-edits.json to "
                    "the slide's new id, or `harvest_edits.py disable KEY`, or apply with --allow-orphans.")
            kHandEditApply.Reorder(Deck, Order, ByKey)
            kHandEditApply.Renumber(Deck)
            if kS.ErrorMode:
                return ""
            Deck.save(Out)
            self.Record(Out)
            S.Report()
            return Out
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kHandEditApply.Apply({NewPath})")
            return ""

    def Resolve(self, Key, Texts, Claimed):
        """The generated key for an override: its own, else the one slide whose text is >= 0.80 alike."""
        if kS.ErrorMode:
            return None
        try:
            S = self.S
            if Key is None or Key in S.Generated:
                return Key
            if not Texts:
                return None
            Want = " ".join(Texts)
            Best, BestR, RunnerR = None, 0.0, 0.0
            for K, G in S.Generated.items():
                if K in Claimed:
                    continue
                Ratio = difflib.SequenceMatcher(None, Want, " ".join(G["texts"])).ratio()
                if Ratio > BestR:
                    Best, BestR, RunnerR = K, Ratio, BestR
                elif Ratio > RunnerR:
                    RunnerR = Ratio
            if BestR >= REKEY_MIN_RATIO and BestR - RunnerR > 0.05:
                S.Outcome["rekeyed"].append(f"{Key} -> {Best} ({BestR:.2f})")
                return Best
            return None
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Resolve")
            return None

    def ApplyOne(self, Deck, Ov, Order, ByKey):
        """Apply one override to the generated deck."""
        if kS.ErrorMode:
            return
        try:
            S, Kind = self.S, Ov["kind"]
            if Kind == "add":
                New = self.Transplant(Deck, Ov, Ov["key"])
                ByKey[Ov["key"]] = New
                Order.append(Ov["key"])
                if self.Place(Ov, Ov["key"], Order):
                    S.Outcome["applied"].append(f"add {Ov['key']}")
                else:
                    Order.remove(Ov["key"])
                    kHandEditApply.Remove(Deck, ByKey.pop(Ov["key"]))
                return
            Claimed = {O["key"] for O in S.Data["overrides"] if O["key"] in S.Generated} - {Ov["key"]}
            Target = self.Resolve(Ov["key"], Ov.get("base_texts"), Claimed)
            if Target is None:
                if Kind == "delete":
                    S.Outcome["applied"].append(f"delete {Ov['key']} (already gone from the spec)")
                else:
                    S.Outcome["orphans"].append(f"{Kind} {Ov['key']}: its slide is no longer in the spec")
                return
            if Kind == "edit" and Ov.get("base_fp") and S.Generated[Target]["gen_fp"] != Ov["base_fp"]:
                S.Outcome["conflicts"].append(Target)
            if Kind == "delete":
                Order.remove(Target)
                kHandEditApply.Remove(Deck, ByKey.pop(Target))
                S.Outcome["applied"].append(f"delete {Target}")
                return
            if Kind == "edit":
                New = self.Transplant(Deck, Ov, Target)
                kHandEditApply.Remove(Deck, ByKey[Target])
                ByKey[Target] = New
                S.Outcome["applied"].append(f"edit {Target}")
            if "after" in Ov and self.Place(Ov, Target, Order) and Kind == "move":
                S.Outcome["applied"].append(f"move {Target}")
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.ApplyOne")
            return

    def Place(self, Ov, Key, Order):
        """Move Key after the override's anchor in Order; False (an orphan) when the anchor is gone."""
        if kS.ErrorMode:
            return False
        try:
            Anchor = Ov.get("after")
            if Anchor is not None and Anchor not in Order:
                Anchor = self.Resolve(Anchor, Ov.get("after_texts"), set())
                if Anchor is None or Anchor not in Order:
                    self.S.Outcome["orphans"].append(f"{Ov['kind']} {Key}: the slide it follows "
                                                     f"({Ov.get('after')}) is gone")
                    return False
            Order.remove(Key)
            Order.insert(0 if Anchor is None else Order.index(Anchor) + 1, Key)
            return True
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Place")
            return False

    def Transplant(self, Deck, Ov, Key):
        """Copy the override's slide from its store into Deck under Key; refuses an unfaithful copy."""
        if kS.ErrorMode:
            return None
        try:
            Source = self.S.Store(Ov["store"]).slides[Ov["store_index"] - 1]
            New = kSlideCopier.CopySlide(Source, Deck)
            kSlideFingerprint.SetKey(New, Key)
            if self.S.Fp.Fingerprint(New) != self.S.Fp.Fingerprint(Source):
                raise ToolReportableException(f"copying {Key} from {Ov['store']} slide {Ov['store_index']} changed "
                                              "its content - the copy is not faithful, so apply stops")
            return New
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Transplant")
            return None

    @staticmethod
    def Remove(Deck, Slide):
        """Take Slide out of Deck."""
        if kS.ErrorMode:
            return
        try:
            for Sld in list(Deck.slides._sldIdLst):
                if Deck.part.related_part(Sld.rId) is Slide.part:
                    Deck.slides._sldIdLst.remove(Sld)
                    Deck.part.drop_rel(Sld.rId)
                    return
            raise ValueError("the slide to remove is not in the deck")
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Remove")
            return

    @staticmethod
    def Reorder(Deck, Order, ByKey):
        """Put the slides in Order and renumber the slide parts (add_slide reuses names after a removal)."""
        if kS.ErrorMode:
            return
        try:
            List, ByPart = Deck.slides._sldIdLst, {}
            for Sld in list(List):
                ByPart[id(Deck.part.related_part(Sld.rId))] = Sld
                List.remove(Sld)
            for Key in Order:
                List.append(ByPart[id(ByKey[Key].part)])
            Deck.part.rename_slide_parts([Sld.rId for Sld in List])
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Reorder")
            return

    @staticmethod
    def Renumber(Deck):
        """Set every PageNumber shape to the slide's real position."""
        if kS.ErrorMode:
            return
        try:
            for No, Slide in enumerate(Deck.slides, 1):
                for Shape in kSlideFingerprint.Walk(Slide.shapes):
                    if Shape.name == FOOTER_SHAPE and Shape.has_text_frame:
                        for Para in Shape.text_frame.paragraphs:
                            for Run in Para.runs:
                                Run.text = re.sub(r"\d+", str(No), Run.text)
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHandEditApply.Renumber")
            return

    def Record(self, DeckPath):
        """Write last-build.json for DeckPath: each slide's key, fingerprint, generated fingerprint and texts."""
        if kS.ErrorMode:
            return
        try:
            S = self.S
            if not os.path.isfile(DeckPath):
                raise ToolInputException(f"deck not found: {DeckPath}")
            Deck = Presentation(DeckPath)
            Keys = S.Fp.Keys(list(Deck.slides))
            Changed = False
            for Key, Slide in zip(Keys, Deck.slides):
                if kSlideFingerprint.Key(Slide) != Key:
                    kSlideFingerprint.SetKey(Slide, Key)  # a slide without an id: store the computed key
                    Changed = True
            if Changed:
                Deck.save(DeckPath)
            Slides = []
            for Key, Slide in zip(Keys, Deck.slides):
                G = S.Generated.get(Key, {})
                Fp = S.Fp.Fingerprint(Slide)
                Slides.append({"key": Key, "fp": Fp, "gen_fp": G.get("gen_fp") or Fp,
                               "texts": G.get("texts") or S.Fp.Texts(Slide)})
            S.Manifest = {"version": MANIFEST_VERSION, "file_sha256": kHandEditStore.FileSha256(DeckPath),
                          "slides": Slides}
            BuildId = kHandEditStore.BuildId(Deck)
            if BuildId:
                S.Manifest["build_id"] = BuildId
            kHandEditStore.WriteJson(S.ManifestPath, S.Manifest)
            print(f"recorded {len(Slides)} slide(s) -> {S.ManifestPath}")
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, f"kHandEditApply.Record({DeckPath})")
            return


class kHarvestEditsApp:
    """Command line."""

    ALIASES = {"manifest": "record", "restore": "apply"}

    def Run(self):
        if kS.ErrorMode:
            return 1
        try:
            Parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
            Parser.add_argument("cmd", choices=["record", "harvest", "apply", "list", "enable", "disable", "drop",
                                                "adopt", "manifest", "restore"])
            Parser.add_argument("target", nargs="?", help="the deck (record, harvest, apply) or the KEY")
            Parser.add_argument("--dir", help="the hand-edit folder (default: hand-edits/ beside the deck)")
            Parser.add_argument("--out", help="apply: the deck to write (default: overwrite the deck given)")
            Parser.add_argument("--edited", help="adopt: the hand-edited deck")
            Parser.add_argument("--base", help="adopt: the build it was edited from")
            Parser.add_argument("--footer-pattern", default="", help="regex for page-number text")
            Parser.add_argument("--allow-orphans", action="store_true")
            Parser.add_argument("--store", help=argparse.SUPPRESS)  # the old option: the folder
            Args = Parser.parse_args()
            Cmd = self.ALIASES.get(Args.cmd, Args.cmd)
            NeedsDeck = Cmd in ("record", "harvest", "apply")
            if (NeedsDeck or Cmd in ("enable", "disable", "drop")) and not Args.target:
                raise ToolInputException(f"{Cmd} needs {'a deck' if NeedsDeck else 'a KEY'}")
            if Cmd == "adopt" and not (Args.edited and Args.base):
                raise ToolInputException("adopt needs --edited and --base")
            Anchor = Args.target if NeedsDeck else (Args.edited or os.path.join(".", "x"))
            Dir = Args.dir or Args.store or os.path.join(os.path.dirname(os.path.abspath(Anchor)), "hand-edits")
            Store = kHandEditStore(Dir, Args.footer_pattern, Args.allow_orphans)
            if Cmd == "record":
                kHandEditApply(Store).Record(Args.target)
            elif Cmd == "harvest":
                kHandEditHarvest(Store).Harvest(Args.target)
            elif Cmd == "apply":
                kHandEditApply(Store).Apply(Args.target, Args.out or Args.target)
            elif Cmd == "adopt":
                kHandEditHarvest(Store).Adopt(Args.edited, Args.base)
            elif Cmd == "list":
                for Ov in Store.Data["overrides"]:
                    print(f"{'on' if Ov.get('enabled', True) else 'off':<3} {Ov['kind']:<6} {Ov['key']:<40} "
                          f"{' | '.join(Ov.get('base_texts') or [])[:60]}")
            elif Cmd == "drop":
                Store.Drop(Args.target)
            else:
                Store.SetEnabled(Args.target, Cmd == "enable")
            return 1 if kS.ErrorMode else 0
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kHarvestEditsApp.Run")
            return 1


if __name__ == "__main__":
    kRun.Main(kHarvestEditsApp)
