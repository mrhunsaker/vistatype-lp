import re
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
BASIC = ROOT / "OpenOffice" / "OOBasicVersion"

GROUPS = {
    "Convert": re.compile(r"(PrepareDocument|ApplyLargePrint|RunLargePrintConversion)\d"),
    "Cleanup": re.compile(r"Cleanup"),
    "Styles": re.compile(r"Paragraph|Styles|NormalizeLargePrintStyles|SetLargePrintStyles|SetSelectedText"),
    "Page": re.compile(r"Page|Graphics|ResizeLargePrintGraphics"),
    "Contents": re.compile(r"Toc|RefPages"),
    "Tables": re.compile(r"Table|Lists|FillEmptyLargePrintTableCells|TransposeFirst"),
    "Tools": re.compile(r"Insert|Links|Template|Report|InspectLargePrintSettings"),
}

class BasicPortStructureTests(unittest.TestCase):
    def test_every_libreoffice_macro_is_present_in_matching_basic_dialog(self):
        source = (ROOT / "LibreOffice/python/vistatype_lp/macros.py").read_text(encoding="utf-8")
        names = re.findall(r"^def ([A-Za-z_]\w*)\(", source, re.M)
        names = [name for name in names if not name.startswith("_")]
        ui = (BASIC / "Basic/VistaTypeUI.bas").read_text(encoding="utf-8")
        for group, pattern in GROUPS.items():
            expected = [name for name in names if pattern.match(name)]
            match = re.search(r"Public Sub " + group + r"\(\)(.*?)End Sub", ui, re.S)
            self.assertIsNotNone(match, group)
            array_match = re.search(r"Array\((.*?)\)", match.group(1), re.S)
            self.assertIsNotNone(array_match, group)
            listed = re.findall(r'"([A-Za-z][A-Za-z0-9]+)"', array_match.group(1))
            self.assertEqual(expected, listed, group)

    def test_seven_toolbar_buttons_and_icon_pairs_are_retained(self):
        xcu = ET.parse(BASIC / "extension/Addons.xcu").getroot()
        text = (BASIC / "extension/Addons.xcu").read_text(encoding="utf-8")
        for label in ("Convert", "Text Cleanup", "Paragraph and Styles", "Page and Graphics",
                      "Contents and Page Numbers", "Tables and Lists", "Tools"):
            self.assertIn(label, text)
        for icon in ("convert", "cleanup", "styles", "page", "contents", "tables", "tools"):
            self.assertIn("icons/" + icon + "_16.png", text)
            self.assertIn("icons/" + icon + "_26.png", text)

    def test_basic_library_sources_and_package_manifest_exist(self):
        for name in ("VistaTypeCore", "VistaTypeConversions", "VistaTypeLegacy", "VistaTypePalette",
                     "VistaTypeLayout", "VistaTypeCommands", "VistaTypeUI"):
            self.assertTrue((BASIC / ("Basic/" + name + ".bas")).is_file(), name)
            self.assertIn("Basic/" + name + "/", (BASIC / "extension/META-INF/manifest.xml").read_text())
        self.assertTrue((BASIC / "build_extension.py").is_file())

    def test_legacy_module_contains_only_explicitly_implemented_operations(self):
        legacy = (BASIC / "Basic/VistaTypeLegacy.bas").read_text(encoding="utf-8")
        for procedure in ("VT_RefreshDocument", "VT_ToggleKeepLinesTogether",
                          "VT_TitleCaseText", "VT_SetImagesInline",
                          "VT_ResizeImagesToPage", "VT_FillEmptyTableCells",
                          "VT_BandAllTables", "VT_RepeatTableHeaders",
                          "VT_InspectLargePrintSettings", "VT_InsertCountedFillLine",
                          "VT_TransposeWriterTable", "VT_ConvertWriterTableToAccessibleList",
                          "VT_ConvertHorizontalTablesToParagraphs", "VT_ConvertWriterTableToColumnText"):
            self.assertIn("Function " + procedure, legacy)
        manifest = (BASIC / "extension/META-INF/manifest.xml").read_text(encoding="utf-8")
        self.assertIn("Basic/VistaTypeLegacy/", manifest)

    def test_public_macro_wrappers_exist_for_implemented_features(self):
        commands = (BASIC / "Basic/VistaTypeCommands.bas").read_text(encoding="utf-8")
        for procedure in ("CleanupMultipleSpaces", "CleanupEnDashSpacing",
                          "CleanupEmDashSpacing", "PageRefresh", "GraphicsInline",
                          "ResizeLargePrintGraphics", "FillEmptyLargePrintTableCells",
                          "TableColorYellowOnWhite", "TableColorGrayScale",
                          "TableColorYellowOnBlack", "TableColorRemove",
                          "TableRepeatHeaderRow", "InspectLargePrintSettings", "InsertCountedFillInLine",
                          "TocCleanText", "TocFormatPageNumbers", "RefPagesAutoTag",
                          "RefPagesTagParagraph", "RefPagesRemoveTag", "RefPagesTagsOnOwnParagraph",
                          "RefPagesColorTags", "RefPagesFormatTagged", "RefPagesFormatStyled",
                          "RefPagesHiddenNumber", "RefPagesFixAroundTables", "RefPagesValidate",
                          "RefPagesFindCandidates", "RefPagesCount", "PageTabStops", "NormalizeLargePrintStyles",
                          "CleanupAbbyyStyles", "ListsToText", "StylesHeadings",
                          "TransposeFirstLargePrintTable", "TableTranspose", "TableToColumnText",
                          "TableToAccessibleList", "ListsHorizontalToVertical",
                          "RunLargePrintConversion18pt",
                          "RunLargePrintConversion24pt", "PageIpadMiniPortrait",
                          "PageTablet11Landscape", "SetSelectedText42pt"):
            self.assertRegex(commands, r"Public Sub " + procedure + r"\(\)")

    def test_preparation_pipeline_is_wired_for_all_font_tiers(self):
        commands = (BASIC / "Basic/VistaTypeCommands.bas").read_text(encoding="utf-8")
        legacy = (BASIC / "Basic/VistaTypeLegacy.bas").read_text(encoding="utf-8")
        palette = (BASIC / "Basic/VistaTypePalette.bas").read_text(encoding="utf-8")
        for size in range(18, 43, 2):
            self.assertRegex(commands, r"Public Sub PrepareDocument" + str(size) + r"pt\(\)")
        self.assertIn("VT_PrepareDocument", legacy)
        self.assertIn("VT_ApplyLargePrintAcrossStories", legacy)
        self.assertIn("VT_ApplyLargePrintStyles", palette)
        self.assertIn("Page dimensions and margins: preserved", legacy)
        self.assertIn("VT_ShowImageDescriptions", legacy)
        self.assertIn("VT_BandAllTables(doc, \"yellow\")", legacy)
        self.assertIn("VT_RefreshDocument(doc)", legacy)

    def test_builder_reuses_original_libreoffice_icon_assets(self):
        builder = (BASIC / "build_extension.py").read_text(encoding="utf-8")
        self.assertIn('REPO / "LibreOffice" / "extension" / "icons"', builder)
        self.assertIn('files["icons/" + icon.name] = icon.read_bytes()', builder)

    def test_hyperlink_adapters_are_wired_and_documented(self):
        legacy = (BASIC / "Basic/VistaTypeLegacy.bas").read_text(encoding="utf-8")
        commands = (BASIC / "Basic/VistaTypeCommands.bas").read_text(encoding="utf-8")
        for procedure in ("VT_ConvertHyperlinksToText", "VT_ConvertHyperlinksToAddresses",
                          "VT_RemoveHyperlinkFormatting", "VT_ProcessHyperlinksInText"):
            self.assertIn(procedure, legacy)
        for procedure in ("LinksShowAddressesAsText", "LinksShowAddresses", "LinksRemove"):
            self.assertRegex(commands, r"Public Sub " + procedure + r"\(\)")

    def test_toc_and_reference_page_operations_are_implemented(self):
        legacy = (BASIC / "Basic/VistaTypeLegacy.bas").read_text(encoding="utf-8")
        commands = (BASIC / "Basic/VistaTypeCommands.bas").read_text(encoding="utf-8")
        for procedure in ("VT_CleanTocText", "VT_FormatTocPageNumbers", "VT_AutoTagPageNumbers",
                          "VT_TagCurrentParagraph", "VT_RemoveCurrentPageTag",
                          "VT_StartPageTagsOnOwnParagraph", "VT_ColorPageTags",
                          "VT_FormatPageNumberBars", "VT_SetTocAndPageNumberTabStops",
                          "VT_ValidatePageTags", "VT_NormalizeParagraphStyles",
                          "VT_CountPageTagParagraphs", "VT_FindPageNumberCandidates",
                          "VT_IsTocPageNumber", "VT_IsPageSegment",
                          "VT_NormalizeParagraphStylesInText"):
            self.assertIn("Function " + procedure, legacy)
        for procedure in ("TocCleanText", "TocFormatPageNumbers", "RefPagesAutoTag",
                          "RefPagesFormatTagged", "RefPagesValidate", "PageTabStops",
                          "NormalizeLargePrintStyles"):
            self.assertRegex(commands, r"Public Sub " + procedure + r"\(\)")

    def test_list_and_paragraph_style_adapters_are_wired(self):
        legacy = (BASIC / "Basic/VistaTypeLegacy.bas").read_text(encoding="utf-8")
        commands = (BASIC / "Basic/VistaTypeCommands.bas").read_text(encoding="utf-8")
        for procedure in ("VT_ConvertWriterListsToText", "VT_FixAbbyyParagraphStyles",
                          "VT_ApplyLegacyHeadingStyles"):
            self.assertIn("Function " + procedure, legacy)
        for procedure in ("ListsToText", "CleanupAbbyyStyles", "StylesHeadings"):
            self.assertRegex(commands, r"Public Sub " + procedure + r"\(\)")
        self.assertIn("Rollback:", legacy)
        self.assertIn("NumberingStyleName", legacy)
        self.assertIn("NumberingRules", legacy)
        self.assertIn("VT_IsPageToken", legacy)
        self.assertIn("VT_CountPageTagParagraphs", commands)
        self.assertIn("VT_FindPageNumberCandidates", commands)

if __name__ == "__main__":
    unittest.main()
