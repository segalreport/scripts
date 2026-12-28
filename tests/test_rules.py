"""
Intent tests for the category patterns: every EFF example must be flagged
with the right label, and each near miss must not be.

    python -m unittest discover -s tests
"""

import importlib.util
import os
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_spec = importlib.util.spec_from_file_location("flock_flag", os.path.join(ROOT, "flock_flag.py"))
ff = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(ff)

BEC = "No-Purpose - Because / Just Because"
PH = "No-Purpose - Placeholder / Don't Know (TBD, idk, blah)"
MASH = "No-Purpose - Keyboard Mashing / Gibberish"
JOKE = "Unprofessional - Joke / Mocking (LOL, LMAO, Haha)"
INS = "Unprofessional - Insult / Profanity / Sexualized"
ROMA = "Racial/Ethnic - Roma / Traveller Targeting"
PROT = "Protest / Political Surveillance"
RIOT = "Civil Unrest / Riot Response"
RV = "Mission Creep - School Residency Verification"
EMP = "Mission Creep - Employment / Background Check"
NOISE = "Mission Creep - Noise Complaint"


UAC = "Immigration - UAC Child Checks (UAC SVI)"

MUST = {
  UAC: ["UAC SVI", "uac svi", "UAC", "unaccompanied alien children", "Safety Verification Initiative"],
  BEC: ["Because","JUST BECAUSE","because","BECAUSE I SAID SO","just because","because i want to",
        "BECAUSE","Just because","because+","becasue","BECAUSE.","Because I felt like it"],
  PH: ["idk","idk lol","blah","TBD","tbd","TBD.","robbery i don't remember the case number leave me alone",
       "N/A","n/a","none","?",".","-","x","unknown","I don't know","t.b.d.","to be determined","blah blah blah"],
  MASH: ["HJKNUILH","uiokjk.kuj","GJLHBNMN","hjhbnmg","iuohjk","asdfga",";'lkjh","/lkjh","lkjhg",
         "gyghkkghghjkghjk","ggyjgyujdsrdghdfhjkghjghk","Investigatafy","investigatafyfdlhjikfgty",
         "jhjhjkhj","Jkhjkhj","loiuiou","ulkuiou","fghjkl","mhgnhjkj","nbvcxcvbn","nmbvcbnm","sdfghj"],
  JOKE: ["LOL","lol","LMAO.","Hehe","Haha","idk lol","lmfao","😂"],
  INS: ["dickhead","d*ckhead","sh*thead","shithead","Sexy.","weird","WEIRD KID","driving around being weird",
        "idiot.","f*ck this new search engine.","fuck this new search engine"],
  ROMA: ["gypsy","g*psy","G*PSY Scam.","GYPSY Scam.","gypsy vehicle","gypsy group","possible gypsy","roma traveler",
         "gypsy ruse","gypsy scam","roma burglary","roma crew burglaries","gypsy case","gypsy concrete vehicle",
         "roma","Roma","Irish Travellers","irish traveler scam","traveler crew","gypsies"],
  PROT: ["no kings","KINGS DAY PROTEST","no king","ATL No Kings Protest","no kings rock threat",
         "Crime Stoppers Tip of causing harm during protests","protest","PROTEST CASE","PROTEST INV.",
         "protest veh.","Protest","DxE Protest Suspect Vehicle","DXE Operation","DXE activity",
         "protesters","picketing","sit-in","demonstrations","demonstrators"],
  RIOT: ["Portland Riots","riot","rioting"],
  RV: ["RV","rv.","residency verification","school residency","Residency","residency investigation","enrollment verification"],
  EMP: ["employment","EMPLOYMENT","employment background inv","pre employment background","Employee Background",
        "Employment Background","background check","background checks"],
  NOISE: ["music","loud music","noise complaint","loud exhaust","Music"],
}

MUST_NOT = {
  UAC: ["guacamole theft", "SVI", "Special Victims Unit SVI follow-up", "vacuum"],
  BEC: ["stopped because of warrant","suspect fled because","Becker", "because-of"],
  PH: ["burglary case TBD","TBD - theft","stolen vehicle","n/a theft","***","","**","known associate","nation","unknown suspect stolen car","Pending warrant felony"],
  MASH: ["property crime","stolen property","liberty","poverty","items strewn about","investigation","Investigative lead",
         "investigate","investigator","million","opinion","pumpkin","Honolulu","Schmidt","LVMPD","NCIC hit","XXXXXX",
         "DOB XX/XX/XXXX","Wojciechowski","Szczepanski","Strzelczyk","ABC1234","case 24-012345","hit and run",
         "aggravated assault","homicide","shoplifting", "kidnapping","Brzezinski","Knightley"],
  JOKE: ["lollipop","Lola","hahn","Hehir","almond","shell", "he he"],
  INS: ["Dick Smith","Moroni UT","fire retardant","Hitchcock","weir","assessment","press charges","Bitcoin"],
  ROMA: ["Romanian crew","Romano","romantic","traveler","suspicious traveler","Travelers Insurance claim","aroma","Roman"],
  PROT: ["visit in progress","deposit in","transit in","king street","Kingston","Flock"],
  RIOT: ["Patriot","patriots","chariot"],
  RV: ["stolen RV","RV theft","rv burglary","residential burglary","serve"],
  EMP: ["employee theft","unemployment fraud","employer"],
  NOISE: ["music store burglary","loudly","noise"],
}


class CategoryIntent(unittest.TestCase):
    def test_examples_are_flagged(self):
        for label, strings in MUST.items():
            for s in strings:
                with self.subTest(label=label, reason=s):
                    self.assertIn(label, ff.categorize(s))

    def test_near_misses_are_not_flagged(self):
        for label, strings in MUST_NOT.items():
            for s in strings:
                with self.subTest(label=label, reason=s):
                    self.assertNotIn(label, ff.categorize(s))

    def test_empty_reason_flags_nothing(self):
        self.assertEqual(ff.categorize(""), [])

    def test_case_number_field(self):
        self.assertIn(JOKE, ff.categorize("theft", case_number="LOL"))
        # Florida's wildlife agency: "ICE" as the reason, "UAC" as the case number.
        self.assertEqual(ff.categorize("ICE", case_number="UAC"), [UAC])
        self.assertNotIn(PH, ff.categorize("theft", case_number="TBD"))


if __name__ == "__main__":
    unittest.main()
