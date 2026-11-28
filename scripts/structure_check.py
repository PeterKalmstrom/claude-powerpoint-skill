"""Structural check of a built deck with an external package validator (Node) - optional, when one is configured.

    python scripts/structure_check.py deck.pptx [more.pptx ...]     -> one line per problem; exit 0 clean, 1 problems
    build_deck.py --check runs it by itself when the validator is found, adding `structure` findings

It reads the file as a package and checks what makes PowerPoint offer a "repair" or drop content without a word:
every part parses and has a content type, every relationship resolves, ids are unique, the child order of the
PresentationML / DrawingML elements follows the schema. python-pptx writes what it is told, so a hand-made
<p:timing> or a copied slide can pass every other check and still be rejected by PowerPoint - this catches that.

Where the validator is: PPTX_VALIDATOR, the path of a Node script run as `node <script> <deck.pptx> ...` that prints
one JSON line per deck: {"File", "Ok", "Parts", "Slides", "Errors": [sentences]}, exit 0 clean / 1 problems /
3 cannot run here. Needs `node` on PATH. Without them it reports "not available" and the build's --check simply
skips it (exit 0 from this script with --optional).
"""
import argparse
import json
import os
import re
import shutil
import subprocess

from kShared import ToolInputException, kRun, kS, kToolException



class kStructureCheck:
    """Runs validate-pptx.cjs and turns its JSON lines into findings."""

    @staticmethod
    def Validator():
        """The validate-pptx.cjs to run, or "" when this machine has none (or no node)."""
        if kS.ErrorMode:
            return ""
        try:
            if not shutil.which("node"):
                return ""
            Script = os.environ.get("PPTX_VALIDATOR", "")
            return Script if Script and os.path.isfile(Script) else ""
        except Exception as e:
            kS.GlobalErrorHandler(e, "kStructureCheck.Validator")
            return ""

    @staticmethod
    def Run(Decks):
        """[{File, Ok, Parts, Slides, Errors}] per deck, or None when the validator is not available."""
        if kS.ErrorMode:
            return None
        try:
            Script = kStructureCheck.Validator()
            if not Script:
                return None
            Proc = subprocess.run(["node", Script] + list(Decks), capture_output=True, text=True, encoding="utf-8",
                                  timeout=600)
            if Proc.returncode == 3:
                return None  # the validator says it cannot run here (no jsdom): same as not installed
            Lines = [json.loads(L) for L in Proc.stdout.splitlines() if L.strip().startswith("{")]
            if len(Lines) != len(Decks):
                raise ToolInputException(f"the validator answered {len(Lines)} of {len(Decks)} decks: "
                                         f"{(Proc.stderr or Proc.stdout)[-400:]}")
            return Lines
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kStructureCheck.Run")
            return None

    @staticmethod
    def SlideOf(Message):
        """The slide a validator message names (ppt/slides/slideN.xml), else 0."""
        if kS.ErrorMode:
            return 0
        try:
            Found = re.search(r"slides/slide(\d+)\.xml", Message)
            return int(Found.group(1)) if Found else 0
        except Exception as e:
            kS.GlobalErrorHandler(e, "kStructureCheck.SlideOf")
            return 0

    @staticmethod
    def AddToReport(Deck, Report):
        """build_deck.py --check: add each structural problem as a `structure` error; nothing when unavailable."""
        if kS.ErrorMode:
            return 0
        try:
            Result = kStructureCheck.Run([Deck])
            if not Result:
                return 0
            SpecOf = {I["slide"]: I["spec_slide"] for I in Report.Items if I.get("slide") and I.get("spec_slide")}
            for Message in Result[0]["Errors"]:
                Slide = kStructureCheck.SlideOf(Message)
                Report.Add(Slide, SpecOf.get(Slide, Slide), "error", "structure",
                           f"PowerPoint would repair or drop this: {Message}")
            return len(Result[0]["Errors"])
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kStructureCheck.AddToReport")
            return 0


class kStructureCheckApp:
    """Command line."""

    def Run(self):
        if kS.ErrorMode:
            return 1
        try:
            Parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
            Parser.add_argument("decks", nargs="+")
            Parser.add_argument("--optional", action="store_true", help="exit 0 when the validator is not available")
            Args = Parser.parse_args()
            Results = kStructureCheck.Run(Args.decks)
            if Results is None:
                print("structure check not available: set PPTX_VALIDATOR to the validator script and put node on PATH")
                return 0 if Args.optional else 2
            for R in Results:
                print(f"{R['File']}: {'ok' if R['Ok'] else 'PROBLEMS'} ({R['Parts']} parts, {R['Slides']} slides)")
                for Message in R["Errors"]:
                    print(f"  structure: {Message}")
            return 0 if all(R["Ok"] for R in Results) else 1
        except kToolException:
            raise
        except Exception as e:
            kS.GlobalErrorHandler(e, "kStructureCheckApp.Run")
            return 1


if __name__ == "__main__":
    kRun.Main(kStructureCheckApp)
