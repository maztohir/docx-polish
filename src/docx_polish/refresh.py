"""Update the page numbers, the table of contents and the lists. Only Microsoft Word can do this well."""
import shutil
import subprocess
import sys
import uuid
from importlib.resources import as_file, files
from pathlib import Path

from .ooxml import W, Package, el

SANDBOX = Path.home() / "Library/Containers/com.microsoft.Word/Data"


def has_word():
    apps = (Path("/Applications/Microsoft Word.app"), Path.home() / "Applications/Microsoft Word.app")
    return sys.platform == "darwin" and any(a.exists() for a in apps)


def with_word(src, out, pdf=None):
    """Open src in Word on macOS, update everything, save it as out. Returns the number of fields."""
    # Word may only read its own folder without asking, so work there
    folder = SANDBOX / "docx-polish"
    folder.mkdir(parents=True, exist_ok=True)
    work = folder / f"docx-polish-{uuid.uuid4().hex[:8]}.docx"
    work_pdf = work.with_suffix(".pdf")
    try:
        shutil.copyfile(src, work)
        with as_file(files(__package__).joinpath("word_refresh.applescript")) as script:
            cmd = ["osascript", str(script), str(work), work.name] + ([str(work_pdf)] if pdf else [])
            r = subprocess.run(cmd, capture_output=True, text=True)
        if r.returncode:
            raise RuntimeError("Word could not refresh the document: " + r.stderr.strip())
        for a, b in ((work, out), (work_pdf, pdf)):
            if b:
                Path(b).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(a, b)
        return int(r.stdout.strip() or 0)
    finally:
        work.unlink(missing_ok=True)
        work_pdf.unlink(missing_ok=True)


def on_open(src, out):
    """Without Word on this machine: tell Word to ask for the update when someone opens the file."""
    pkg = Package(src)
    settings = pkg.xml("word/settings.xml")
    if settings is None:
        raise ValueError("the document has no settings.xml")
    for e in settings.findall(W + "updateFields"):
        settings.remove(e)
    # these come before updateFields in the order Word wants
    before = ("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "
              "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts "
              "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader "
              "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState "
              "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge "
              "revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride "
              "styleLockTheme styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone "
              "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
              "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
              "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
              "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData "
              "noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter "
              "noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent "
              "alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt "
              "showXMLTags alwaysMergeEmptyNamespace").split()
    pos = sum(1 for e in settings if e.tag in {W + b for b in before})
    settings.insert(pos, el("updateFields", val="true"))
    pkg.save(out)
