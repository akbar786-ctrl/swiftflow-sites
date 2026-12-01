"""
Updates the Guidance tab of the team's 'Collection Template draft' for the configuration-multiple model
(Enter BDU-PSU Configurations = make-up of ONE unit; Match Day / Wider Tournament PSU lines = total officers as a
multiple of it, with hours) and removes leftover test entries. Edits the XML in place so everything else is kept.

Usage: python3 update_draft_guidance.py <draft.xlsx> <out.xlsx>
"""
import os
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import finish_v2 as F  # noqa: E402
from finish_v2 import inject  # noqa: E402

GUIDANCE = {
    "B10": "1. Complete the Enter BDU-PSU Configurations tab first, then the Match Day Resource, Wider Tournament "
           "Resource and Pan London tabs.",
    "B20": "PSU / BDU configurations (Enter BDU-PSU Configurations tab)",
    "C20": "On the Enter BDU-PSU Configurations tab, enter your force's make-up of ONE unit - the number of officers "
           "in each role and rank - for each deployment location, risk level and day. For example, a Level 2 PSU of "
           "1 PSU Commander (Inspector), 3 Sergeants and 21 Constables is entered as 1, 3 and 21 (column T shows a "
           "worked example). Then, on the Match Day Resource and Wider Tournament Resource tabs, enter the total "
           "officers for each role and rank as a multiple of that configuration, with the hours per officer. For "
           "example, 2 PSUs of 1 / 3 / 21 are entered as 2, 6 and 42. Hours are entered on the Match Day and Wider "
           "Tournament tabs only; the configuration tab records officer numbers, not hours.",
    "B21": "Pan London tab",
    "B22": "Match Day only and Non-Match Day resources",
    "C22": "Resources marked (Match Day) or (Match Day Only) should be completed in the Match Day columns only. "
           "Resources marked (Non-Match Day) should be completed in the Match Day -2, Match Day -1 and Match Day +1 "
           "columns only. In Stadium public order lines are Match Day only. Any columns that do not apply to a "
           "particular resource are hatched and do not require data entry.",
    "C24": "Once any white cell for a day on a line is filled, the other white cells for that day turn red until "
           "they are completed. Enter 0 where no hours are required, so the line can be costed correctly.",
    "B24": "Missing figures",
    "C27": "Mutual Aid Requested lines should be used to record the resources required from other forces. For mutual "
           "aid resources, please enter the Tour of Duty (ToD) required for that resource in the Chargeable Hours "
           "field, as this information is used for costing and will vary by skill and resource type. As a result, "
           "Opportunity Hours are hatched for all Mutual Aid Requested lines, including In Stadium lines.",
    "C40": "The rank of the officers recorded on that line (for example, Inspector, Sergeant, or Constable).",
    "C41": "The number of officers required for that day. On PSU / BDU lines, enter the total officers for that role "
           "and rank - a multiple of your configuration (e.g. 2 PSUs of 1 / 3 / 21 = 2, 6 and 42).",
    "B46": "Enter BDU-PSU Configurations",
    "C46": "Your force's officers in each role and rank for ONE PSU / BDU, by deployment location, risk level and "
           "day (e.g. 1 / 3 / 21).",
    "D46": "ESSENTIAL if you require any PSUs / BDUs",
    "B56": "[  ]  Enter BDU-PSU Configurations tab completed for every PSU / BDU you require, and the PSU / BDU lines "
           "on the Match Day and Wider Tournament tabs are multiples of it.",
    "B57": "[  ]  Every line used has all its white cells completed (0 where no Opportunity or Chargeable Hours are "
           "required) and no red cells remain.",
}
CLEAR = {"Guidance": ["F31"], "Match Day Resource": ["CB59", "BQ119"],
         "Enter BDU-PSU Configurations": ["D13", "D14", "D15", "D16", "D17"]}
TEXT = {"Wider Tournament Resource ": {"G62": "Sergeants ", "G64": "Sergeants "}}
TALLER = {"Guidance": {20: 92, 22: 64, 27: 64, 41: 34, 46: 34, 56: 30}}


def main(src, out):
    z = zipfile.ZipFile(src)
    files = {n: z.read(n) for n in z.namelist()}
    edits = {"Guidance": GUIDANCE}
    edits.update(TEXT)
    for name in set(edits) | set(CLEAR) | set(TALLER):
        part = inject.sheet_part(files, name)
        sh = F.Sheet(files[part])
        for ref, text in edits.get(name, {}).items():
            c, r = F.col_idx(ref)
            sh.set_text(r, c, text)
        for ref in CLEAR.get(name, []):
            el = sh.cells.get(ref)
            if el is not None:
                for ch in list(el):
                    el.remove(ch)
                el.attrib.pop("t", None)
        for r, h in TALLER.get(name, {}).items():
            sh.cell(r, 2)
            sh.rows[r].set("ht", str(h))
            sh.rows[r].set("customHeight", "1")
        files[part] = sh.xml()
    F.drop_calc_chain(files)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in z.namelist():
            if n in files:
                zo.writestr(z.getinfo(n), files[n])


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
