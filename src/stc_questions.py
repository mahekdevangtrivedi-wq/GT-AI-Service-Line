# -*- coding: utf-8 -*-
"""Discovery questions for the STC Bahrain AI & automation discovery session (used by the deck and the observer sheet)."""
LENSES = [("Repetitive", "Work done the same way, again and again"),
          ("Time", "Work that takes longer than it should"),
          ("Resource", "Work that uses more people, effort or systems than it should")]

# (theme, question, signal, [repetitive prompt, time prompt, resource prompt])
QUESTIONS = [
 ("Vision", "What is your vision for how AI and automation could shape STC Bahrain's customer experience, operations and growth over the next two to three years?", "AI + AUTOMATION",
  ["Which work would you love never to do by hand again?", "Where would speed change the customer or business outcome most?", "Where would freeing up people and systems create the most value?"]),
 ("Core processes", "Walk us through the processes that keep the business running day to day - which ones come to mind first, and who owns them?", "AI + AUTOMATION",
  ["Which run on a fixed routine, over and over?", "Which are slowest end to end - order to activation, billing, support?", "Which rely on the most people, systems or hand-offs?"]),
 ("Repetitive work", "Which tasks do your teams repeat every day, week or month with very little variation?", "AUTOMATION",
  ["Re-keying, copy-paste, reconciliations, recurring reports?", "How many hours a week does this take?", "How many people, tools or systems are involved?"]),
 ("Delays & hand-offs", "Where does work wait, queue or bounce between teams - and what does that delay cost customers or the business?", "AUTOMATION",
  ["Do the same delays recur in the same places?", "Where is cycle time longer than customers or SLAs expect?", "Who is chasing, escalating or fixing as a result?"]),
 ("Effort & resources", "Which activities take more people, effort or budget than you feel they should?", "AI + AUTOMATION",
  ["Is the effort spent on routine, rules-based steps?", "Does it stretch peak periods or turnaround times?", "Which human or technical resources are over-stretched or costly?"]),
 ("Manual checks", "Where do you depend on manual checks, spreadsheets, emails or approvals that you wish happened automatically?", "AUTOMATION",
  ["Which checks follow clear rules every time?", "Which approvals or checks cause waiting?", "Whose time do they use - and are they error-prone?"]),
 ("Data & decisions", "Where do you make decisions, serve customers or detect problems using large volumes of data, documents or conversations - and where would faster insight or prediction help?", "AI",
  ["Which analyses or reviews repeat on similar data?", "Where does information arrive faster than people can act on it?", "Where do experts spend time searching, reading or summarising?"]),
 ("Today's tools", "What AI or automation tools, platforms or pilots do you already use or have tried - what worked, and what did not?", "CURRENT STATE",
  ["Which tools do teams already use again and again?", "Where did they save time - or fail to?", "What effort or cost does it take to run and maintain them?"]),
 ("Barriers", "What would hold this back - data quality and access, system integration, skills, security, privacy and regulation, or culture?", "READINESS",
  ["Which blockers keep coming back?", "What would delay a first success?", "Which skills, budget or technical resources are missing?"]),
 ("First 90 days", "If we could help with one thing in the next 90 days, what would it be - and how would you know it worked?", "PRIORITY",
  ["Which quick win removes a repeated task?", "Which would save the most time?", "Which would free the most people or cost?"]),
]
PARTS = [("Part 1", "Vision & processes", "Set the scene", range(0, 2)),
         ("Part 2", "Spotting opportunities", "Repetitive  ·  Time  ·  Resource", range(2, 7)),
         ("Part 3", "Readiness & priorities", "Where you are today and where to start", range(7, 10))]
