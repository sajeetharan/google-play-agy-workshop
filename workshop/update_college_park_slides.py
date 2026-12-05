"""Refresh College Park content and styling, preserving artwork and animations."""

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
import re
import zipfile
from io import BytesIO
import qrcode

from lxml import etree
from pptx import Presentation

from update_demo_slides import (
    NS, fitted_lines, relationships, replace_body, resolve_part, serialize, tag,
)


ROOT = Path(__file__).parent
NAMES = (
    "Less_Babysitting_Better_Code_DevFest_College_Park_2026",
    "Less_Babysitting_Better_Code_DevFest_College_Park_2026_Animated",
)
TIMES = (
    "00:00-01:00", "01:00-02:00", "02:00-03:00", "03:00-05:00",
    "05:00-06:00", "06:00-07:00", "07:00-09:00", "09:00-11:00",
    "11:00-12:00", "12:00-13:00", "13:00-14:00", "14:00-16:00",
    "16:00-19:00", "19:00-21:00", "21:00-24:00", "24:00-25:00",
    "25:00-26:00", "26:00-29:00", "29:00-34:00", "34:00-35:00",
    "35:00-40:00",
)
MODEL_TITLE = "Choose the model for the task"
MODEL_TEXT = {
    2: "ANTIGRAVITY / MODEL CHOICE",
    3: MODEL_TITLE,
    4: "Match task risk, latency and quota. Use the selector below the prompt; options depend on plan.",
    12: "Small, clear task",
    13: "Use a faster model.\n\nLow / Medium thinking\nwhen supported.\n\nGood for wording, tests,\nand focused edits.",
    17: "Hard, unclear task",
    18: "Try a stronger reasoner.\n\nHigh / Extra thinking\nwhen supported.\n\nGood for architecture,\nsubtle bugs and trade-offs.",
    22: "Plan + execute",
    23: "Orchestrator, if available.\n\nPlanner reviews the work;\nfaster executor implements.\n\nStill inspect the diff,\ntests and real behavior.",
}
MODEL_NOTES = (
    "Antigravity has a model selector below the conversation prompt box. Pick from "
    "the models actually available to your account; greyed-out options require a "
    "different plan. Supported models expose Low, Medium, High, and sometimes Extra "
    "thinking levels. Thinking effort is separate from permissions and Plan mode. "
    "For a small wording change, prefer a fast model and modest effort. For unclear "
    "architecture or a subtle bug, try deeper reasoning, then measure whether the "
    "result improves. These are starting heuristics, not model benchmarks or guarantees. "
    "Orchestrator is an eligible-plan option that coordinates a planner/reviewer and "
    "an executor within one conversation, not a prompt router or parallel-agent swarm. "
    "In the App, eligible plans can configure it in Settings > Models > Orchestrator "
    "Settings; enterprise choices differ. The selected model persists across messages; "
    "changing it mid-run applies after the current turn finishes or is cancelled. "
    "Rehearse the same bounded task, compare correctness, diff size, latency and quota "
    "use, and keep the same checks. A stronger model cannot repair missing requirements "
    "or grant tool permissions. Open the selector live only if time allows; do not "
    "promise a particular model or entitlement. Official source, checked 4 December 2026: "
    "https://antigravity.google/docs/models"
)
TIMES_WITH_MODEL = (
    *TIMES[:7], "09:00-11:00", "11:00-12:00", "12:00-13:00",
    "13:00-14:00", "14:00-15:00", "15:00-17:00", "17:00-19:00",
    *TIMES[13:],
)
POLL_TITLE = "What did your agent promote you to?"
POLL_TEXT = {
    2: "AUDIENCE POLL / AI-ASSISTED CODING",
    3: POLL_TITLE,
    4: "Reply 1, 2 or 3 in the meeting chat. Which one feels most familiar?",
    12: "A faster developer.",
    13: '"Nice. It did the boring bit."',
    17: "A full-time reviewer.",
    18: '"It compiles. But is it right?"',
    22: "An agent babysitter.",
    23: '"No. Not that file. Again."',
}
POLL_NOTES = (
    "Who got promoted to engineering manager this year, without the promotion? "
    "What did your agent promote you to? Share one, two or three in the chat: "
    "a faster developer, a full-time reviewer, or an agent babysitter. "
    "Nice, it did the boring bit. It compiles, but is it right? "
    "No, not that file, again. I've been all three. "
    "I wanted to stop repeating the same correction. That's what this talk is about: "
    "less babysitting, better code."
)
TIMES_WITH_POLL = (
    TIMES_WITH_MODEL[0], "01:00-02:00", "02:00-02:30", "02:30-03:00",
    *TIMES_WITH_MODEL[3:],
)
KEEP_SLIDES = tuple(number for number in range(1, 24) if number not in (7, 11, 18))
COMPACT_TIMES = (
    "00:00-01:00", "01:00-02:00", "02:00-02:30", "02:30-03:00",
    "03:00-05:00", "05:00-07:00", "07:00-09:00", "09:00-11:00",
    "11:00-13:00", "13:00-14:00", "14:00-15:00", "15:00-17:00",
    "17:00-19:00", "19:00-21:00", "21:00-25:00", "25:00-26:00",
    "26:00-29:00", "29:00-34:00", "34:00-35:00", "35:00-40:00",
)
DEMO_REPO = "https://github.com/sajeetharan/name-race-agent-workshop"
COMPACT_NOTES = {
    6: "Other coding tools include GitHub Copilot, Cursor and Claude Code. Today we focus on the Antigravity workflow, not a tool ranking.",
    12: "Antigravity App is a standalone desktop command center for agent conversations, plans and diffs. IDE integration brings the agent into your existing editor through an extension. The App and the VS Code extension are different surfaces, not the same application. Earlier Antigravity IDE releases were a standalone editor; distinguish those from the current App and IDE-extension workflow. In the App, use Ctrl+K and Files to find project files; do not expect the conversation sidebar to be an editor Explorer. In VS Code, the Explorer and editor remain available, with the Antigravity extension supplying agent chat and review. The PRD, plan, approved tool scope and verification still matter on either surface. Official sources checked 5 December 2026: https://antigravity.google/docs/overview/ and https://antigravity.google/docs/ide/extensions/vscode/",
    17: "Antigravity is the development agent building the application. The optional Gemini commentator is a separate bounded application agent: one anonymous read, no scoring or room control. The full distinction is visible in the code and tool trace.",
}


def rebuild_repository_qr(root, entries, part, changed):
    tree = root.find("p:cSld/p:spTree", namespaces=NS)
    old_picture = next((node for node in tree if node.xpath(
        './p:nvPicPr/p:cNvPr[@name="College Park repository QR"]', namespaces=NS)), None)
    picture_id = (old_picture.find("p:nvPicPr/p:cNvPr", namespaces=NS).get("id")
                  if old_picture is not None else
                  str(max(int(value) for value in root.xpath(".//p:cNvPr/@id", namespaces=NS)) + 1))
    for node in list(tree):
        identities = node.xpath("./p:nvSpPr/p:cNvPr | ./p:nvPicPr/p:cNvPr", namespaces=NS)
        if identities and (identities[0].get("name", "").startswith("Name Race QR module ")
                           or identities[0].get("name") == "College Park repository QR"):
            tree.remove(node)
    for shape_id in (11, 13):
        body = root.xpath(f'.//p:sp[p:nvSpPr/p:cNvPr/@id="{shape_id}"]/p:txBody', namespaces=NS)
        if body:
            replace_body(body[0], [""])
    label = root.xpath('.//p:sp[p:nvSpPr/p:cNvPr/@id="12"]/p:spPr/a:xfrm/a:off', namespaces=NS)[0]
    label.set("y", str(168 * 12700))
    text_color(root.xpath('.//p:sp[p:nvSpPr/p:cNvPr/@id="12"]', namespaces=NS)[0], "20344B")
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=20, border=4)
    qr.add_data(DEMO_REPO)
    qr.make(fit=True)
    image = BytesIO()
    qr.make_image(fill_color="black", back_color="white").save(image, format="PNG")
    media = "ppt/media/college-park-repository-qr.png"
    entries[media] = image.getvalue()
    rel_name, rels = relationships(entries, part)
    if rel_name in changed:
        rels = etree.fromstring(changed[rel_name])
    if not any(rel.get("Id") == "rIdCollegeParkQR" for rel in rels):
        etree.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
                         Id="rIdCollegeParkQR", Type=NS["r"] + "/image",
                         Target="../media/college-park-repository-qr.png")
    changed[rel_name] = serialize(rels)
    picture = etree.SubElement(tree, tag("p:pic"))
    nv = etree.SubElement(picture, tag("p:nvPicPr"))
    etree.SubElement(nv, tag("p:cNvPr"), id=picture_id, name="College Park repository QR",
                     descr="Scan to open the Name Race demo source repository.")
    etree.SubElement(nv, tag("p:cNvPicPr"))
    etree.SubElement(nv, tag("p:nvPr"))
    fill = etree.SubElement(picture, tag("p:blipFill"))
    etree.SubElement(fill, tag("a:blip"), attrib={tag("r:embed"): "rIdCollegeParkQR"})
    etree.SubElement(etree.SubElement(fill, tag("a:stretch")), tag("a:fillRect"))
    props = etree.SubElement(picture, tag("p:spPr"))
    transform = etree.SubElement(props, tag("a:xfrm"))
    etree.SubElement(transform, tag("a:off"), x=str(510 * 12700), y=str(195 * 12700))
    etree.SubElement(transform, tag("a:ext"), cx=str(180 * 12700), cy=str(180 * 12700))
    etree.SubElement(etree.SubElement(props, tag("a:prstGeom"), prst="rect"), tag("a:avLst"))


def compact_presentation(entries, changed):
    root = etree.fromstring(entries["ppt/presentation.xml"])
    ids = root.find(tag("p:sldIdLst"))
    if len(ids) == 20:
        return
    assert len(ids) == 23
    rel_name, rels = relationships(entries, "ppt/presentation.xml")
    targets = {rel.get("Id"): resolve_part("ppt/presentation.xml", rel.get("Target")) for rel in rels}
    for number, node in enumerate(list(ids), 1):
        if number not in KEEP_SLIDES:
            ids.remove(node)
            relation = next(rel for rel in rels if rel.get("Id") == node.get(tag("r:id")))
            slide_part = targets[relation.get("Id")]
            slide_rels_name, slide_rels = relationships(entries, slide_part)
            notes_part = next(resolve_part(slide_part, rel.get("Target")) for rel in slide_rels
                              if rel.get("Type").endswith("/notesSlide"))
            notes_rels_name, _ = relationships(entries, notes_part)
            for name in (slide_part, slide_rels_name, notes_part, notes_rels_name):
                entries.pop(name)
                changed.pop(name, None)
            rels.remove(relation)
            for section_id in root.xpath('.//*[local-name()="section"]//*[local-name()="sldId"]'):
                if section_id.get("id") == node.get("id"):
                    section_id.getparent().remove(section_id)
    changed["ppt/presentation.xml"] = serialize(root)
    changed[rel_name] = serialize(rels)
    types = etree.fromstring(entries["[Content_Types].xml"])
    for node in list(types):
        if node.get("PartName") and node.get("PartName").lstrip("/") not in entries:
            types.remove(node)
    changed["[Content_Types].xml"] = serialize(types)
    app = etree.fromstring(entries["docProps/app.xml"])
    app.find("{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}Slides").text = "20"
    changed["docProps/app.xml"] = serialize(app)
TEXT = {
    1: {6: "DevFest Talk"},
    2: {14: "Scan QR | Join | Answer 3 questions"},
    4: {18: "Act as a TypeScript app builder.\n\nBuild Name Race: 120 nicknames,\nthree questions, colored cars.\n\nCode ranks; humans control.\n\nOptional AI; verify both screens."},
    10: {19: "Node 24.13+ / npm 11+.\n\nStrict build + test suite.\n\nNo ADK or key needed.\n\nAI OFF is honest.\n\nKeep a working reference."},
    18: {12: "npm run dev\n\n# Host/phone actions -> real MCP\njoin_room -> submit_answer -> read_room\nhost_control: START / CLOSE_NEXT\n\n# Optional AI: set key privately; restart\nread_race_summary -> phase + style\n\n# Inspect actual call / result trace"},
    19: {
        13: "Scan QR; use a nickname.\n\nUp to 120 entries.\n\nThree talk questions.\n\nOne final answer each.\n\nCorrect: 100 points / 1/3.",
        23: "Create room; no password.\n\nReview START.\n\nClose & open next: one click.\n\nQuestion 3: show podium.\n\nRESET / DELETE: review.",
    },
    21: {4: "Code, Skills, MCP examples, and build steps."},
}
REPLACEMENTS = (
    ("answer five questions", "answer three questions"),
    ("the five questions", "the three questions"),
    ("moves a car twenty percent", "moves a car one third of the track"),
    ("moves the car twenty percent", "moves the car one third of the track"),
    ("The authenticated host controls the room.",
     "Only the browser that created the room controls it; no password login is required."),
)
EXTRA_NOTES = {
    1: "Online event: 5 December 2026. The published event window is 11:00 AM-12:30 PM EST, not a confirmed individual speaker slot. This deck is paced for the speaker-confirmed 40 minutes, including five minutes of Q&A.",
    9: "Distinguish Antigravity App, standalone IDE, and extension surfaces. In the App, Ctrl+K then Files opens project files; the conversation sidebar is not a VS Code-style Explorer.",
    13: "Use one small approved wording change only. Do not spend the slot rebuilding the entire app. If discovery is unavailable, show the file and disclose that loading was not demonstrated.",
    18: "Use a fresh room in the creator's browser. The public app requires no host password; a signed HttpOnly room cookie restricts controls. Keep the existing browser/cookies and share only the QR. The live quiz currently contains three recap questions from the coding-agent talk: briefs, Skills, and verification. Do not describe those questions as Antigravity product trivia.",
    19: "Use Close & open next question once per question; no typed CLOSE or NEXT is needed. Closing question three shows the podium. Each correct answer earns 100 points; maximum 300 and car progress 33.33/66.67/100 percent. START, RESET and DELETE still require explicit typed review. Do not change questions or deploy during the audience race. If the live site is unavailable, use a rehearsed local host/phone walkthrough and do not invent audience results.",
    21: "Hard stop at minute 40. Reserve these final five minutes for questions. Thank GDG College Park. Reopen the repository QR after answering questions.",
}
PRESENTER_CUE = re.compile(
    r"^(YOUR TURN|CHAT|PREDICT|REFLECT|SPOT IT|CHECK|DECIDE|QUICK CHECK|PLAY|RECAP) \|"
)
POLISHED_TEXT = {
    3: {
        2: "FROM IDEA TO PRD",
        3: "A good PRD removes the agent's guesswork",
        4: "PRD = Product Requirements Document. Define the outcome before the implementation.",
        12: "User + problem",
        13: "Who is it for?\n\nWhat problem matters?\n\nWhat outcome is useful?",
        17: "Scope + boundaries",
        18: "Must-haves and non-goals.\n\nConstraints and permissions.\n\nOpen questions, not guesses.",
        22: "Proof + edge cases",
        23: "Measurable acceptance criteria.\n\nFailure and empty states.\n\nEvidence for every requirement.",
    },
    4: {
        2: "PRD / NAME RACE EXAMPLE",
        3: "Write requirements the agent can test",
        4: "Small and specific beats long and vague. Keep product intent separate from build tasks.",
        12: "Product intent + scope",
        13: "Audience: online talk attendees.\nGoal: a quick, shared recap.\n\nQR join; up to 120 nicknames.\nThree questions + leaderboard.\n\nNo login or AI-decided scores.",
        17: "Acceptance + edge cases",
        18: "Correct answer: 100 points.\nDuplicate answer: rejected.\nCreator browser controls room.\n\nClose question 3 -> podium.\nNo AI key -> quiz still works.\n\nVerify host + phone behavior.",
    },
    5: {
        3: "PRD -> PLAN -> EVIDENCE",
        6: "The PRD says what and why. The plan says how. Verification proves the result.",
        13: "PRD",
        14: "Outcome and users.\n\nScope and non-goals.\n\nTestable acceptance criteria.",
        18: "Plan",
        19: "Resolve missing decisions.\n\nMap requirements to tasks.\n\nReview risks and tool access.",
        23: "Evidence",
        24: "Check every criterion.\n\nTest errors and edge cases.\n\nReview diff + real behavior.",
    },
    9: {
        3: "Use the PRD to steer Antigravity",
        4: "Give the agent relevant context. Review the plan. Build one approved slice at a time.",
        10: "Attach + clarify",
        11: "Reference PRD.md and\nrelevant project files.\n\nAsk about missing decisions.\n\nDo not invent requirements.",
        14: "Plan + build",
        15: "Ask for a plan before edits.\n\nMap criteria to tasks + tests.\n\nReview scope and tool access.\n\nImplement a small slice.",
        18: "Verify + reuse",
        19: "Check every acceptance item.\n\nRun tests + inspect the UI.\n\nUpdate PRD when scope changes.\n\nReuse workflow in a Skill.",
    },
    10: {4: "Start with a trusted workspace, a signed-in account, and a reviewed project."},
    11: {
        2: "ANTIGRAVITY / APP + IDE",
        3: "Antigravity App or your IDE?",
        4: "Different surfaces for the same agent workflow. Choose where you want to work.",
        12: "Antigravity App",
        14: "Standalone desktop command center.\n\nConversations, plans and diffs.\n\nManage work beyond one editor.\n\nFind files: Ctrl+K -> Files.",
        18: "Inside your IDE",
        19: "Extension in your existing editor.\n\nVS Code: Explorer + source editing.\n\nAgent chat, plans and inline diffs.\n\nKeep your editor workflow.",
    },
    14: {19: "Focused instructions.\n\nExplicit activation.\n\nHost discovery required.\n\nProject rules still apply.\n\nReviewed, tested changes."},
    18: {20: "One read-only MCP tool.\n\nAnonymous summary only.\n\nModel chooses style only.\n\nCode validates facts.\n\nNo scores or winners by AI."},
    19: {
        12: "npm run dev\n\nRuntime MCP\njoin_room -> submit_answer -> read_room\nhost_control: START / CLOSE_NEXT\n\nOptional commentary\nread_race_summary -> phase + style\n\nEvidence: tool call + returned result",
        16: "Real MCP without a key.\n\nAI OFF is not reasoning.\n\nAnonymous facts only.\n\nFailures stay visible.\n\nAI is optional.",
    },
}
POLISH_NOTES = {
    10: "Prepare the demo in advance; use the repository to repeat setup afterward.",
    14: "Show the instruction excerpt and full Skill in the repo. Ask for name-race-builder, check host discovery, and review before edits.",
    18: "This is an excerpt, not a complete function. Inspect src/agent.ts and run npm run check.",
    19: "Set any optional API key privately and restart before the talk. Inspect the actual tool call/result trace. Rehearse Gemini privately.",
}
PRD_NOTES = {
    3: "A PRD is a Product Requirements Document. It is not a giant prompt or a list of technologies. It explains who we are helping, what problem we are solving, and what success looks like. For an agent, the most useful parts are scope, non-goals, constraints, acceptance criteria and edge cases. If we do not know a decision, write it as an open question. The agent should ask, not quietly choose for us.",
    4: "Here is a small PRD for Name Race. Our user is an attendee in an online talk, and our goal is a quick shared recap. The scope is QR joining, up to 120 nicknames, three questions and a leaderboard. Login and AI-decided scoring are non-goals. Now make done observable: a correct answer earns 100 points, a duplicate answer is rejected, and only the creator browser controls the room. Closing question three shows the podium. The quiz still works without an AI key. Those statements become checks on the host and phone, not just a confident agent reply. A complete PRD also settles tie-breaking, room expiry, late joins, failure states and privacy. Start with the important decisions, then expand only where needed.",
    5: "Keep these three artifacts distinct. The PRD is what and why. The implementation plan is how: files, tasks, risks, dependencies and tests. Evidence is what actually happened. A plan is not a permission grant, and a passing build is not proof that every requirement works. Map each acceptance criterion to a test or an observed behavior. If scope changes, update the PRD and plan instead of accumulating contradictory chat instructions.",
    9: "In Antigravity, I keep a small PRD.md beside the project and explicitly reference it with the relevant files. PRD.md is our project convention here, not a special built-in filename or a guarantee of automatic loading. My request is: read the PRD and project rules, identify missing decisions, and propose an implementation plan mapping each acceptance criterion to tasks and verification. Do not edit yet. I review that plan, settle the open questions, and approve one small implementation slice with the appropriate tool permissions. Then I ask for the diff, test results and evidence for each acceptance item. Planning does not remove approval boundaries. The PRD captures this product's requirements; a Skill captures a reusable way of working, and MCP supplies scoped tool access.",
}


def solid_fill(element, color):
    fills = [child for child in element if etree.QName(child).localname in
             ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")]
    index = element.index(fills[0]) if fills else 0
    for fill in fills:
        element.remove(fill)
    fill = etree.Element(tag("a:solidFill"))
    etree.SubElement(fill, tag("a:srgbClr"), val=color)
    element.insert(index, fill)


def text_color(shape, color):
    for properties in shape.xpath(".//a:defRPr | .//a:rPr | .//a:endParaRPr", namespaces=NS):
        if properties.find(tag("a:hlinkClick")) is None:
            solid_fill(properties, color)
            properties.attrib.pop("u", None)


def google_theme(root):
    accents = ("1A73E8", "188038", "C5221F")
    tints = ("E8F0FE", "E6F4EA", "FCE8E6")
    for node in root.xpath("./p:cSld/p:spTree/p:sp", namespaces=NS):
        props = node.find(tag("p:spPr"))
        transform = props.find(tag("a:xfrm"))
        if transform is None:
            continue
        offset, extent = transform.find(tag("a:off")), transform.find(tag("a:ext"))
        x, y, width, height = (int(value) / 12700 for value in
                              (offset.get("x"), offset.get("y"), extent.get("cx"), extent.get("cy")))
        value = "\n".join(node.xpath("./p:txBody//a:t/text()", namespaces=NS))
        for effects in list(props.findall(tag("a:effectLst"))):
            props.remove(effects)
        etree.SubElement(props, tag("a:effectLst"))
        effect_ref = node.find("p:style/a:effectRef", namespaces=NS)
        if effect_ref is not None:
            effect_ref.set("idx", "0")
        geom = props.find(tag("a:prstGeom"))
        if geom is not None and geom.get("prst") == "roundRect":
            adjustments = geom.find(tag("a:avLst"))
            if adjustments is not None:
                for child in list(adjustments):
                    adjustments.remove(child)
                etree.SubElement(adjustments, tag("a:gd"), name="adj", fmla="val 4000")
        if not value and height > 220 and x in (36.75, 259.5, 482.25, 480.75, 371.25):
            for fill in list(props):
                if etree.QName(fill).localname in ("solidFill", "gradFill", "noFill"):
                    props.remove(fill)
            props.insert(2, etree.Element(tag("a:noFill")))
            line = props.find(tag("a:ln"))
            if line is not None:
                for child in list(line):
                    line.remove(child)
                etree.SubElement(line, tag("a:noFill"))
        elif not value and height > 220 and y >= 80 and width < 720:
            solid_fill(props, "FFFFFF")
            line = props.find(tag("a:ln"))
            if line is not None:
                line.set("w", "9525")
                solid_fill(line, "DADCE0")
        if not value and 153 <= y <= 155 and 30 <= height <= 35:
            solid_fill(props, tints[0 if x < 200 else 1 if x < 400 else 2])
        if not value and 150 <= y <= 152 and width == height == 6:
            current = props.xpath("./a:solidFill/a:srgbClr/@val", namespaces=NS)
            colors = {"EA4335": "EA4335", "FBBC04": "FBBC04", "34A853": "34A853"}
            if current and current[0] in colors:
                solid_fill(props, colors[current[0]])
        if value in ("VIBE", "TOOLS", "SETUP", "SKILLS", "MCP", "AGENT") and height <= 16:
            selected = bool({"185ABC", "1A73E8"}.intersection(
                props.xpath("./a:solidFill/a:srgbClr/@val", namespaces=NS)))
            solid_fill(props, "1A73E8" if selected else "F1F3F4")
            text_color(node, "FFFFFF" if selected else "5F6368")
        elif value.isdigit() and width == height == 17:
            solid_fill(props, "1A73E8")
            text_color(node, "FFFFFF")
        elif value:
            if 156 <= y <= 158:
                color = accents[0 if x < 200 else 1 if x < 400 else 2]
            elif y < 40:
                color = "1A73E8"
            elif y >= 378:
                color = "5F6368"
            elif y < 100:
                color = "202124"
            elif 100 <= y < 142:
                color = "5F6368"
            else:
                color = "202124"
            text_color(node, color)
            for link in node.xpath(".//a:rPr[a:hlinkClick]", namespaces=NS):
                solid_fill(link, "1A73E8")
        if not value and y == 98.25 and height == 24.75:
            solid_fill(props, "E8F0FE")
        if y >= 400 and width == 720:
            for fill in list(props):
                if etree.QName(fill).localname in ("solidFill", "gradFill", "noFill"):
                    props.remove(fill)
            gradient = etree.Element(tag("a:gradFill"), rotWithShape="1")
            stops = etree.SubElement(gradient, tag("a:gsLst"))
            for start, end, color in ((0, 24999, "4285F4"), (25000, 49999, "EA4335"),
                                      (50000, 74999, "FBBC04"), (75000, 100000, "34A853")):
                for position in (start, end):
                    etree.SubElement(etree.SubElement(stops, tag("a:gs"), pos=str(position)),
                                     tag("a:srgbClr"), val=color)
            etree.SubElement(gradient, tag("a:lin"), ang="0", scaled="1")
            props.insert(2, gradient)


def polish_slide(root, slide, number, title_template, header_fills):
    shapes = {int(node.get("id")): node.getparent().getparent()
              for node in root.xpath(".//p:sp/p:nvSpPr/p:cNvPr", namespaces=NS)}
    moved = []
    if number == 11:
        geometry = {
            9: (36.75, 147, 321, 226.5), 10: (33, 142.5, 321, 226.5),
            11: (42, 153.75, 303, 33.75), 12: (49.5, 156.75, 288, 27.75),
            14: (47.25, 200.25, 292.5, 154.5),
            15: (371.25, 147, 321, 226.5), 16: (367.5, 142.5, 321, 226.5),
            17: (376.5, 153.75, 303, 33.75), 18: (384, 156.75, 288, 27.75),
            19: (381.75, 200.25, 292.5, 154.5), 26: (331, 134, 17, 17),
        }
        for shape_id, (x, y, width, height) in geometry.items():
            transform = shapes[shape_id].find("p:spPr/a:xfrm", namespaces=NS)
            transform.find(tag("a:off")).set("x", str(round(x * 12700)))
            transform.find(tag("a:off")).set("y", str(round(y * 12700)))
            transform.find(tag("a:ext")).set("cx", str(round(width * 12700)))
            transform.find(tag("a:ext")).set("cy", str(round(height * 12700)))
        for shape_id in (11, 12):
            geom = shapes[shape_id].find("p:spPr/a:prstGeom", namespaces=NS)
            geom.set("prst", "roundRect" if shape_id == 11 else "rect")
        header_props = shapes[11].find(tag("p:spPr"))
        header_props.replace(header_props.find(tag("a:prstGeom")),
                             deepcopy(shapes[17].find("p:spPr/a:prstGeom", namespaces=NS)))
        for shape_id in (11, 12, 13):
            node = shapes[shape_id]
            props = node.find(tag("p:spPr"))
            for effects in list(props.findall(tag("a:effectLst"))):
                props.remove(effects)
            etree.SubElement(props, tag("a:effectLst"))
            style = node.find(tag("p:style"))
            if style is not None:
                node.remove(style)
        properties = shapes[12].find(tag("p:spPr"))
        for fill in properties.findall(tag("a:solidFill")):
            properties.remove(fill)
        if properties.find(tag("a:noFill")) is None:
            properties.insert(2, etree.Element(tag("a:noFill")))
        dot_props = shapes[13].find(tag("p:spPr"))
        for fill in list(dot_props.findall(tag("a:solidFill"))):
            dot_props.remove(fill)
        if dot_props.find(tag("a:noFill")) is None:
            dot_props.insert(2, etree.Element(tag("a:noFill")))
        for shape_id in (12, 14, 18, 19):
            body = shapes[shape_id].find(tag("p:txBody"))
            frame = body.find(tag("a:bodyPr"))
            for key in ("lIns", "rIns", "tIns", "bIns"):
                frame.set(key, "0")
            for props in body.xpath(".//a:defRPr | .//a:rPr", namespaces=NS):
                latin = props.find(tag("a:latin"))
                if latin is not None:
                    latin.set("typeface", "Google Sans")
                props.set("b", "1" if shape_id in (12, 18) else "0")
            if shape_id in (12, 18):
                frame.set("anchor", "ctr")
                for props in body.xpath(".//a:pPr", namespaces=NS):
                    props.set("algn", "ctr")
    for shape in slide.shapes:
        if not shape.has_text_frame or not shape.text:
            continue
        if PRESENTER_CUE.match(shape.text) or shape.text == "Scope -> review -> evidence":
            moved.append(shape.text)
            replace_body(shapes[shape.shape_id].find(tag("p:txBody")), [""])
    for shape_id, value in POLISHED_TEXT.get(number, {}).items():
        shape = next(shape for shape in slide.shapes if shape.shape_id == shape_id)
        if number == 11 and shape_id in (12, 14, 18, 19):
            lines, size, leading = value.split("\n"), 13.5 if shape_id in (12, 18) else 12.75, 1.22
        else:
            lines, size, leading = fitted_lines(value, shape)
        replace_body(shapes[shape_id].find(tag("p:txBody")), lines, size=size, leading=leading)
    if number in (5, 18, 21):
        titles = {5: "PRD -> plan -> verified code",
                  18: "Bound the loop. Keep the facts in code.",
                  21: "Less babysitting. Better code."}
        title = shapes[4]
        title.find(tag("p:spPr")).replace(
            title.find("p:spPr/a:xfrm", namespaces=NS),
            deepcopy(title_template.find("p:spPr/a:xfrm", namespaces=NS)))
        title.replace(title.find(tag("p:txBody")), deepcopy(title_template.find(tag("p:txBody"))))
        replace_body(title.find(tag("p:txBody")), [titles[number]], size=30)
        replace_body(shapes[5].find(tag("p:txBody")), [""])
        transform = shapes[6].find("p:spPr/a:xfrm", namespaces=NS)
        transform.find(tag("a:off")).set("y", str(round(105.75 * 12700)))
        transform.find(tag("a:ext")).set("cy", str(round(27.75 * 12700)))
    if number == 22:
        for shape_id in (179, 180, 181, 182):
            replace_body(shapes[shape_id].find(tag("p:txBody")), [""])
        for shape_id, top in ((175, 168), (176, 194), (177, 238), (178, 264)):
            shapes[shape_id].find("p:spPr/a:xfrm/a:off", namespaces=NS).set("y", str(top * 12700))
    background = root.find("p:cSld/p:bg/p:bgPr", namespaces=NS)
    if background is not None:
        solid_fill(background, "FFFFFF")
    active = ("VIBE" if number <= 5 else "TOOLS" if number <= 9 else
              "SETUP" if number <= 12 else "SKILLS" if number <= 14 else
              "MCP" if number <= 16 else "AGENT")
    code_ids = {14: 14, 16: 14, 18: 15, 19: 12}
    for shape in slide.shapes:
        if shape.shape_id not in shapes:
            continue
        node = shapes[shape.shape_id]
        properties = node.find(tag("p:spPr"))
        body = node.find(tag("p:txBody"))
        value = "\n".join(body.xpath(".//a:t/text()", namespaces=NS)) if body is not None else ""
        transform = properties.find(tag("a:xfrm"))
        offset, extent = transform.find(tag("a:off")), transform.find(tag("a:ext"))
        x, y, width, height = (int(value) / 12700 for value in
                              (offset.get("x"), offset.get("y"), extent.get("cx"), extent.get("cy")))
        if width == 720 and height == 405:
            solid_fill(properties, "FFFFFF")
        if value in ("VIBE", "TOOLS", "SETUP", "SKILLS", "MCP", "AGENT") and width == 49 and height == 16:
            solid_fill(properties, "185ABC" if value == active else "EEF3FA")
            text_color(node, "FFFFFF" if value == active else "475569")
            continue
        if number == 15 and shape.shape_id == 2:
            for fill in properties.findall(tag("a:solidFill")):
                properties.remove(fill)
            if properties.find(tag("a:noFill")) is None:
                properties.insert(2, etree.Element(tag("a:noFill")))
        if 146 <= y <= 148 and height > 220 and not value:
            solid_fill(properties, "FFFFFF")
            line = properties.find(tag("a:ln"))
            if line is not None:
                for child in list(line):
                    line.remove(child)
                etree.SubElement(line, tag("a:noFill"))
        if 142 <= y <= 143 and height > 220:
            code_panel = number in code_ids and x == 33 and width == 430.5
            solid_fill(properties, "20344B" if code_panel else "FFFFFF")
            line = properties.find(tag("a:ln"))
            if line is not None:
                solid_fill(line, "20344B")
                line.set("w", "11430")
        if 153 <= y <= 155 and 30 <= height <= 35 and not value:
            index = 0 if x < 200 else 1 if x < 400 else 2
            fills = [child for child in properties if etree.QName(child).localname in ("solidFill", "gradFill")]
            if fills:
                properties.replace(fills[0], deepcopy(header_fills[index]))
            line = properties.find(tag("a:ln"))
            if line is not None:
                for child in list(line):
                    line.remove(child)
                etree.SubElement(line, tag("a:noFill"))
        if value.isdigit() and width == height == 17:
            solid_fill(properties, "4285F4")
            line = properties.find(tag("a:ln"))
            if line is not None:
                solid_fill(line, "4285F4")
            text_color(node, "FFFFFF")
        elif value:
            if shape.shape_id == code_ids.get(number):
                color = "FFFFFF"
            elif y >= 378:
                color = "475569"
            elif y < 40:
                color = "20344B" if number == 1 else "4285F4"
            elif 42 <= y < 100:
                color = "20344B"
            elif 100 <= y < 142:
                color = "475569"
            elif 155 <= y < 190:
                color = "FFFFFF" if number != 22 else "20344B"
            else:
                color = "2F4C6F"
            if number != 1:
                text_color(node, color)
    return moved

def insert_slide(entries, title, source_index, insert_index, expected_count):
    presentation = etree.fromstring(entries["ppt/presentation.xml"])
    rel_name, rels = relationships(entries, "ppt/presentation.xml")
    targets = {rel.get("Id"): resolve_part("ppt/presentation.xml", rel.get("Target")) for rel in rels}
    ids = presentation.find(tag("p:sldIdLst"))
    parts = [targets[node.get(tag("r:id"))] for node in ids]
    accepted_titles = {title}
    if title == POLL_TITLE:
        accepted_titles.add("How are you using AI-assisted coding today?")
        if len(parts) == 23 and "A good PRD removes the agent's guesswork" in etree.fromstring(
                entries[parts[1]]).xpath(".//a:t/text()", namespaces=NS):
            return
    if any(accepted_titles.intersection(etree.fromstring(entries[part]).xpath(".//a:t/text()", namespaces=NS))
           for part in parts):
        return
    assert len(parts) == expected_count
    source = parts[source_index]
    number = max(int(re.search(r"slide(\d+)\.xml$", part)[1]) for part in parts) + 1
    new_part = f"ppt/slides/slide{number}.xml"
    notes_number = max(int(re.search(r"notesSlide(\d+)\.xml$", part)[1])
                       for part in entries if re.search(r"notesSlides/notesSlide\d+\.xml$", part)) + 1
    new_notes = f"ppt/notesSlides/notesSlide{notes_number}.xml"
    slide_rel_name, slide_rels = relationships(entries, source)
    for rel in slide_rels:
        if rel.get("Type").endswith("/notesSlide"):
            old_notes = resolve_part(source, rel.get("Target"))
            rel.set("Target", f"../notesSlides/notesSlide{notes_number}.xml")
    _, notes_rels = relationships(entries, old_notes)
    for rel in notes_rels:
        if rel.get("Type").endswith("/slide"):
            rel.set("Target", f"../slides/slide{number}.xml")
    slide_root = etree.fromstring(entries[source])
    title_body = slide_root.xpath('.//p:sp[p:nvSpPr/p:cNvPr/@id="3"]/p:txBody', namespaces=NS)[0]
    replace_body(title_body, [title])
    entries[new_part] = serialize(slide_root)
    entries[f"ppt/slides/_rels/slide{number}.xml.rels"] = serialize(slide_rels)
    entries[new_notes] = entries[old_notes]
    entries[f"ppt/notesSlides/_rels/notesSlide{notes_number}.xml.rels"] = serialize(notes_rels)
    relationship_id = f"rId{max(int(rel.get('Id')[3:]) for rel in rels) + 1}"
    etree.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
                     Id=relationship_id, Type=NS["r"] + "/slide", Target=f"slides/slide{number}.xml")
    node = etree.Element(tag("p:sldId"), id=str(max(int(node.get("id")) for node in ids) + 1),
                         attrib={tag("r:id"): relationship_id})
    ids.insert(insert_index, node)
    entries["ppt/presentation.xml"] = serialize(presentation)
    entries[rel_name] = serialize(rels)
    types = etree.fromstring(entries["[Content_Types].xml"])
    for part, kind in ((new_part, "slide"), (new_notes, "notesSlide")):
        etree.SubElement(types, "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
                         PartName="/" + part,
                         ContentType=f"application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml")
    entries["[Content_Types].xml"] = serialize(types)
    app = etree.fromstring(entries["docProps/app.xml"])
    count = app.find("{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}Slides")
    if count is not None:
        count.text = str(expected_count + 1)
    entries["docProps/app.xml"] = serialize(app)


def update(path):
    with zipfile.ZipFile(path) as archive:
        infos = archive.infolist()
        entries = {info.filename: archive.read(info.filename) for info in infos}
    original_entries = entries.copy()
    if len(Presentation(path).slides) != 20:
        insert_slide(entries, MODEL_TITLE, 5, 7, 21)
        insert_slide(entries, POLL_TITLE, 3, 1, 22)
    presentation = etree.fromstring(entries["ppt/presentation.xml"])
    _, rels = relationships(entries, "ppt/presentation.xml")
    targets = {rel.get("Id"): resolve_part("ppt/presentation.xml", rel.get("Target")) for rel in rels}
    parts = [targets[node.get(tag("r:id"))] for node in presentation.findall(".//" + tag("p:sldId"))]
    compact = len(parts) == 20
    poll = etree.fromstring(entries[parts[1]] if compact else entries[parts[6]])
    for node in poll.xpath("./p:timing | ./p:transition | .//a:hlinkClick | .//a:hlinkMouseOver", namespaces=NS):
        node.getparent().remove(node)
    entries[parts[1]] = serialize(poll)
    # Read the augmented package without asking python-pptx to rewrite existing parts.
    from io import BytesIO
    package = BytesIO()
    with zipfile.ZipFile(package, "w") as archive:
        for name, content in entries.items():
            archive.writestr(name, content)
    package.seek(0)
    deck = Presentation(package)
    assert len(parts) == len(deck.slides) in (20, 23)
    template = etree.fromstring(entries[parts[1]])
    title_template = template.xpath('.//p:sp[p:nvSpPr/p:cNvPr/@id="3"]', namespaces=NS)[0]
    header_fills = [template.xpath(f'.//p:sp[p:nvSpPr/p:cNvPr/@id="{shape_id}"]/p:spPr/*[self::a:gradFill or self::a:solidFill]',
                                  namespaces=NS)[0] for shape_id in (11, 16, 21)]
    changed = {}
    for position, (part, slide) in enumerate(zip(parts, deck.slides), 1):
        number = KEEP_SLIDES[position - 1] if compact else position
        is_poll = number == 2
        base_number = number if number == 1 else number - 1
        old_number = base_number if base_number < 8 else base_number - 1
        is_model = base_number == 8
        root = etree.fromstring(entries[part])
        updates = POLL_TEXT if is_poll else MODEL_TEXT if is_model else TEXT.get(old_number, {})
        if is_model or is_poll:
            for link in root.xpath(".//a:hlinkClick | .//a:hlinkMouseOver", namespaces=NS):
                link.getparent().remove(link)
        for shape_id, value in updates.items():
            shape = next(shape for shape in slide.shapes if shape.shape_id == shape_id)
            lines, size, leading = fitted_lines(value, shape)
            body = root.xpath(f'.//p:sp[p:nvSpPr/p:cNvPr/@id="{shape_id}"]/p:txBody', namespaces=NS)[0]
            replace_body(body, lines, size=size, leading=leading)
        for node in root.xpath(".//a:t", namespaces=NS):
            if re.fullmatch(r"\d{2} / (20|21|22|23)", node.text or ""):
                if number in KEEP_SLIDES:
                    node.text = f"{KEEP_SLIDES.index(number) + 1:02} / 20"
        moved = polish_slide(root, slide, 0 if is_poll else base_number, title_template, header_fills)
        changed[part] = serialize(root)
        _, slide_rels = relationships(entries, part)
        notes_part = next(resolve_part(part, rel.get("Target")) for rel in slide_rels
                          if rel.get("Type").endswith("/notesSlide"))
        notes = etree.fromstring(entries[notes_part])
        body = notes.xpath('.//p:sp[p:nvSpPr/p:nvPr/p:ph/@type="body"]/p:txBody', namespaces=NS)[0]
        text = slide.notes_slide.notes_text_frame.text
        if number == 12:
            text = COMPACT_NOTES[12]
        if is_poll and POLL_NOTES not in text:
            text = POLL_NOTES
        if is_model and MODEL_NOTES not in text:
            text = MODEL_NOTES
        if not is_poll and base_number in PRD_NOTES:
            text = PRD_NOTES[base_number]
        time = (COMPACT_TIMES[KEEP_SLIDES.index(number)] if number in KEEP_SLIDES
                else TIMES_WITH_POLL[number - 1])
        prefix = f"PRESENTER TIMING {time} (40 minutes including Q&A).\n"
        # Replace our generated preface rather than growing notes on repeated runs.
        if text.startswith("PRESENTER TIMING "):
            text = text.split("\n", 1)[1]
        for old, new in REPLACEMENTS:
            text = text.replace(old, new)
        extra = None if is_model or is_poll else EXTRA_NOTES.get(old_number)
        if extra and extra not in text:
            text += "\n" + extra
        for note in [*moved, None if is_poll else POLISH_NOTES.get(base_number)]:
            if note and note not in text:
                text += "\nPresenter cue: " + note
        compact_note = COMPACT_NOTES.get(number)
        if compact_note and compact_note not in text:
            text += "\n" + compact_note
        replace_body(body, (prefix + text).split("\n"))
        changed[notes_part] = serialize(notes)
        if base_number == 22:
            rel_name, slide_rels = relationships(entries, part)
            used = set(root.xpath(".//@r:id", namespaces=NS))
            for rel in list(slide_rels):
                if rel.get("Type").endswith("/hyperlink") and rel.get("Id") not in used:
                    slide_rels.remove(rel)
            changed[rel_name] = serialize(slide_rels)
            rebuild_repository_qr(root, entries, part, changed)
            changed[part] = serialize(root)
        google_theme(root)
        changed[part] = serialize(root)
    closing_part = parts[-1]
    compact_presentation(entries, changed)
    with NamedTemporaryFile(dir=path.parent, suffix=".pptx", delete=False) as handle:
        temporary = Path(handle.name)
    try:
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as archive:
            for info in infos:
                if info.filename in entries:
                    archive.writestr(info, changed.get(info.filename, entries[info.filename]))
            for name in entries.keys() - original_entries.keys():
                archive.writestr(name, changed.get(name, entries[name]))
        with zipfile.ZipFile(temporary) as archive:
            assert set(archive.namelist()) == set(entries)
            for part, original in entries.items():
                current = archive.read(part)
                if part not in changed:
                    assert current == original, part
                if part in parts:
                    for expression in (".//p:cNvPr/@id", ".//a:xfrm", ".//p:timing",
                                       ".//p:transition", ".//p:pic", ".//a:hlinkClick"):
                        if part in (parts[1], closing_part):
                            continue
                        if part == parts[KEEP_SLIDES.index(9) if compact else 8] and expression == ".//a:hlinkClick":
                            continue
                        if part in tuple(parts[KEEP_SLIDES.index(n) if compact else n - 1]
                                         for n in (6, 12, 19, 22, 23)) and expression == ".//a:xfrm":
                            continue
                        def values(content):
                            return [node if isinstance(node, str) else etree.tostring(node)
                                    for node in etree.fromstring(content).xpath(expression, namespaces=NS)]
                        assert values(original) == values(current), (part, expression)
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)
    print(f"Updated {path.name}: 20 slides, static repository QR, 40-minute timings, retained animations preserved.")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", choices=NAMES, action="append",
                        help="Update only the named deck; repeat to select multiple decks.")
    args = parser.parse_args()
    for name in args.deck or NAMES:
        update(ROOT / f"{name}.pptx")
