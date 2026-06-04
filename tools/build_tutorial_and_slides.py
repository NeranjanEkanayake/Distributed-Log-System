from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptInches
from pptx.util import Pt as PptPt


ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT.parent
INDEX = "MS26909950"
TUTORIAL_OUT = OUT_DIR / f"SE5090 Project Teaching Tutorial - {INDEX}.docx"
SLIDES_OUT = OUT_DIR / f"SE5090 Distributed Log System Presentation - {INDEX}.pptx"

TITLE = "Distributed Log Aggregation and Severity Analysis System"
BLUE = "1F3864"
LIGHT_BLUE = "D9EAF7"
GRAY = "F3F6F8"


def latest_output() -> dict:
    path = ROOT / "outputs" / "latest.json"
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


RUN = latest_output()


def result_rows():
    table = RUN.get("result", {}).get("table", [])
    samples = RUN.get("result", {}).get("uniqueSamples", {})
    rows = []
    for row in table:
        severity = row.get("severity", "")
        rows.append(
            [
                severity,
                str(row.get("finalCount", 0)),
                str(len(samples.get(severity, []))),
            ]
        )
    return rows


def set_cell_fill(cell, fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_doc_table(doc, headers, rows):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        set_cell_fill(hdr[i], BLUE)
        for run in hdr[i].paragraphs[0].runs:
            run.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)
    doc.add_paragraph()


def add_code(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(9)
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), GRAY)
    p_pr.append(shd)


def bullet(doc, items):
    for item in items:
        doc.add_paragraph(item, style="List Bullet")


def number(doc, items):
    for item in items:
        doc.add_paragraph(item, style="List Number")


def heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(31, 56, 100)


def make_tutorial():
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run("Teaching Tutorial\n")
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(31, 56, 100)
    r2 = title.add_run(TITLE)
    r2.bold = True
    r2.font.size = Pt(16)

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(f"Student Index: {INDEX}\n").bold = True
    meta.add_run(f"Generated: {datetime.now().strftime('%B %d, %Y')}")
    doc.add_page_break()

    heading(doc, "1. How to Use This Tutorial")
    doc.add_paragraph(
        "Use this document as your teaching guide. It explains the project from "
        "the beginner level first, then gradually moves into the distributed "
        "algorithms, code walkthrough, demo flow and viva-style questions."
    )
    heading(doc, "Teaching objectives", 2)
    bullet(
        doc,
        [
            "Explain what problem the project solves.",
            "Describe each distributed role: Coordinator, Mapper, Validator and Aggregator.",
            "Explain why each node has a sidecar process.",
            "Show how one command runs the whole cluster.",
            "Walk through how a log file becomes a final severity table.",
            "Defend the design using fault tolerance, scalability and consistency ideas.",
        ],
    )
    heading(doc, "Suggested 60 minute teaching structure", 2)
    add_doc_table(
        doc,
        ["Time", "Topic", "Teaching goal"],
        [
            ["0-5 min", "Problem and use case", "Make the audience understand why distributed log aggregation is useful."],
            ["5-15 min", "Architecture", "Introduce the 4 roles and the sidecar pattern."],
            ["15-30 min", "End-to-end flow", "Trace one log file through partition, map, validate and aggregate."],
            ["30-40 min", "Code walkthrough", "Show the important files and functions."],
            ["40-50 min", "Demo", "Run npm run demo:start and inspect outputs/latest.json."],
            ["50-60 min", "Fault tolerance and Q&A", "Explain retries, breaker, heartbeat, quorum and idempotency."],
        ],
    )

    heading(doc, "2. Project in Plain English")
    doc.add_paragraph(
        "This system takes a large log file and counts how many log lines belong "
        "to each severity level: INFO, DEBUG, WARNING, ERROR and CRITICAL. "
        "Instead of doing all work in one process, it splits the file into "
        "partitions and sends those partitions to multiple mapper nodes. "
        "Validators independently recompute mapper results. Only validated "
        "results are sent to the aggregator, which produces the final table."
    )
    add_code(
        doc,
        "Input:  logs/HealthApp_2k.log (2000 lines)\n"
        "Output: INFO=245, DEBUG=1751, WARNING=0, ERROR=4, CRITICAL=0",
    )
    heading(doc, "Simple analogy", 2)
    bullet(
        doc,
        [
            "Coordinator = teacher assigning pages of a book to students.",
            "Mappers = students counting keywords on their assigned pages.",
            "Validators = other students checking whether the counts are correct.",
            "Aggregator = student who adds all accepted counts into the final result.",
            "Sidecar = assistant beside every student who handles all communication and keeps records.",
        ],
    )

    heading(doc, "3. How to Run the Project")
    doc.add_paragraph("Open one terminal at the project root:")
    add_code(doc, "cd \"D:\\SLIIT MSc\\SE5090 - Distributed Computing\\distributed-log-system\"")
    doc.add_paragraph("Install dependencies once:")
    add_code(doc, "npm install")
    doc.add_paragraph("Run the complete distributed cluster with one command:")
    add_code(doc, "npm run demo:start")
    doc.add_paragraph("Auto-exit after the job completes:")
    add_code(doc, "$env:DEMO_EXIT='1'; npm run demo:start")
    heading(doc, "What the command does", 2)
    number(
        doc,
        [
            "Checks Node.js version, log file existence, demo ports and output folders.",
            "Starts six logical nodes: coordinator, aggregator, two validators and two mappers.",
            "Starts one sidecar process beside each node.",
            "Waits until all nodes register with the coordinator.",
            "Submits logs/HealthApp_2k.log as a job.",
            "Waits for final aggregation.",
            "Writes outputs/<jobId>.json and outputs/latest.json.",
            "Prints a final severity table in the terminal.",
        ],
    )

    heading(doc, "4. Repository Tour")
    add_doc_table(
        doc,
        ["Path", "Purpose", "Teach it as"],
        [
            ["src/app/coordinator.js", "Registry, heartbeats, partitioning, dispatch and output JSON", "The manager"],
            ["src/app/mapper.js", "Parses partitions and asks validators for approval", "The worker"],
            ["src/app/validator.js", "Recomputes counts independently", "The checker"],
            ["src/app/aggregator.js", "Combines validated counts and ignores duplicates", "The final calculator"],
            ["src/sidecar/index.js", "Proxy, retries, circuit breaker, metrics and logging", "The communication assistant"],
            ["src/lib/parseLines.js", "Severity classifier and file slicing helpers", "The log-reading brain"],
            ["scripts/start-demo-local.mjs", "One-command launcher", "The demo button"],
            ["outputs/latest.json", "Full latest result", "The evidence file"],
        ],
    )

    heading(doc, "5. Architecture")
    add_code(
        doc,
        "Operator\n"
        "  |\n"
        "  v\n"
        "Coordinator + Sidecar\n"
        "  |-- sends partition 1 --> Mapper-1 + Sidecar\n"
        "  |-- sends partition 2 --> Mapper-2 + Sidecar\n"
        "             |                     |\n"
        "             v                     v\n"
        "        Validator-1 + Sidecar, Validator-2 + Sidecar\n"
        "             |                     |\n"
        "             +------ accepted -----+\n"
        "                    v\n"
        "             Aggregator + Sidecar\n"
        "                    v\n"
        "          outputs/<jobId>.json",
    )
    heading(doc, "Why sidecars matter", 2)
    bullet(
        doc,
        [
            "All inter-node communication goes through sidecars.",
            "Application code does not need to implement retry or breaker logic repeatedly.",
            "Every request is logged with request id, direction and latency.",
            "Metrics are exposed through /sidecar/metrics.",
            "If communication protocol changes later, most changes stay inside the sidecar.",
        ],
    )

    heading(doc, "6. End-to-End Flow")
    number(
        doc,
        [
            "Nodes start and register with the coordinator.",
            "Coordinator builds the cluster snapshot: mappers, validators, aggregator and epoch.",
            "User submits a log file path.",
            "Coordinator counts the lines in the file.",
            "Coordinator splits the file into equal line ranges.",
            "Coordinator sends each partition to a mapper.",
            "Mapper parses the partition and counts severity levels.",
            "Mapper sends the claim to all validators.",
            "Validators independently parse the same partition and compare counts.",
            "If the mapper gets quorum approval, it commits the partition to the aggregator.",
            "Aggregator adds the counts, using an idempotency key to ignore duplicates.",
            "Coordinator detects all partitions complete and writes the output JSON.",
        ],
    )

    heading(doc, "7. Work Distribution Algorithm")
    doc.add_paragraph(
        "The project uses line-range partitioning plus round-robin mapper assignment."
    )
    add_code(
        doc,
        "lineCount = 2000\n"
        "mapperCount = 2\n"
        "base = ceil(2000 / 2) = 1000\n\n"
        "partition 0: lines 1-1000    -> mapper-1\n"
        "partition 1: lines 1001-2000 -> mapper-2",
    )
    bullet(
        doc,
        [
            "It balances load because each mapper receives roughly the same number of lines.",
            "If more mappers join, the next job uses a new cluster snapshot and creates smaller partitions.",
            "In-flight jobs keep their original snapshot to avoid inconsistent rebalancing.",
        ],
    )

    heading(doc, "8. Severity Parsing")
    doc.add_paragraph("The parser uses two passes:")
    number(
        doc,
        [
            "Explicit severity token matching: INFO, DEBUG, WARNING, WARN, ERROR, CRITICAL.",
            "Heuristic inference for logs without explicit tokens, such as HealthApp logs.",
        ],
    )
    add_doc_table(
        doc,
        ["Severity", "Example heuristic keywords"],
        [
            ["CRITICAL", "fatal, panic, crash, out of memory, deadlock"],
            ["ERROR", "exception, error, fail, aborted, denied, not found"],
            ["WARNING", "warn, timeout, retry, deprecated, slow, invalid"],
            ["DEBUG", "debug, trace, onCreate, onReceive, calculateXxx, getXxx, setXxx"],
            ["INFO", "Any other non-empty line"],
        ],
    )

    heading(doc, "9. Validation and Consensus")
    doc.add_paragraph(
        "Each mapper sends its result to the validators. The validators re-read "
        "the same chunk file and recompute the counts. A partition is accepted "
        "only when the mapper receives quorum approval."
    )
    add_code(doc, "quorumNeeded = floor(numberOfValidators / 2) + 1\nFor 2 validators: floor(2 / 2) + 1 = 2")
    bullet(
        doc,
        [
            "This gives strong correctness per partition.",
            "If a validator sees different counts, it rejects the mapper claim.",
            "The mapper commits only after majority acceptance.",
        ],
    )

    heading(doc, "10. Aggregation and Idempotency")
    doc.add_paragraph(
        "The aggregator receives only validated results. It adds severity counts "
        "partition by partition. Duplicate submissions are prevented using an "
        "idempotency key."
    )
    add_code(doc, "idempotencyKey = jobId:partitionId:quorumToken")
    bullet(
        doc,
        [
            "If a retry sends the same partition again, the aggregator recognizes the key.",
            "The duplicate commit is ignored.",
            "This makes at-least-once delivery safe.",
        ],
    )

    heading(doc, "11. Output JSON")
    doc.add_paragraph(
        "Every completed job writes outputs/<jobId>.json and outputs/latest.json. "
        "This is the main evidence file for explaining the demo."
    )
    add_doc_table(
        doc,
        ["JSON section", "Meaning"],
        [
            ["jobId/status/timestamps", "Job identity and timing"],
            ["logFile", "Input log path and line count"],
            ["cluster", "Mappers, validators, aggregator and epoch"],
            ["workDistribution", "Partitions, line ranges and mapper assignment"],
            ["validation", "Validator count and quorum rule"],
            ["aggregation", "Aggregation algorithm and idempotency key"],
            ["consistency", "Strong/eventual consistency explanation"],
            ["result", "Severity table, counts and unique samples"],
            ["sidecarMetrics", "Metrics from every sidecar at completion"],
        ],
    )
    if RUN:
        heading(doc, "Latest run result", 2)
        add_doc_table(doc, ["Severity", "Final Count", "Unique Messages"], result_rows())
        doc.add_paragraph(
            f"Total counted: {RUN.get('result', {}).get('totalCounted', 0)} lines. "
            f"Job duration: {RUN.get('durationMs', 0)} ms."
        )

    heading(doc, "12. Fault Tolerance")
    add_doc_table(
        doc,
        ["Problem", "Mechanism", "Explanation"],
        [
            ["Temporary request failure", "p-retry", "Sidecar retries with backoff."],
            ["Repeated peer failure", "Circuit breaker", "Sidecar opens the breaker and fails fast."],
            ["Node disappears", "Heartbeat pruning", "Coordinator removes stale node after missed heartbeats."],
            ["Wrong mapper result", "Validator quorum", "Partition rejected unless validators agree."],
            ["Duplicate commit", "Idempotency key", "Aggregator ignores repeated partition submissions."],
        ],
    )

    heading(doc, "13. Scalability")
    bullet(
        doc,
        [
            "Add more mappers to reduce per-mapper partition size.",
            "Add more validators to increase fault tolerance.",
            "Mappers and validators are stateless across jobs, so they are easy to scale horizontally.",
            "For a real multi-machine deployment, data/chunks can be replaced with shared object storage.",
            "The sidecar abstraction makes it easier to replace HTTP with gRPC or messaging later.",
        ],
    )

    heading(doc, "14. Consistency Guarantees")
    add_doc_table(
        doc,
        ["Area", "Guarantee", "Reason"],
        [
            ["Per partition", "Strong", "Aggregator receives only quorum-validated results."],
            ["Final aggregation", "Eventual", "Counts converge as all partitions commit."],
            ["Duplicate handling", "Idempotent", "Aggregator stores seen idempotency keys."],
            ["Delivery", "At least once", "Sidecars retry; idempotency makes retries safe."],
        ],
    )

    heading(doc, "15. Code Walkthrough Script")
    add_doc_table(
        doc,
        ["Step", "Open this file", "What to explain"],
        [
            ["1", "package.json", "npm run demo:start is the main demo entry point."],
            ["2", "scripts/start-demo-local.mjs", "It launches all nodes and sidecars from one command."],
            ["3", "src/app/coordinator.js", "Registry, partitioning, dispatch and output writer."],
            ["4", "src/lib/parseLines.js", "Explicit token parsing plus heuristic inference."],
            ["5", "src/app/mapper.js", "Parse partition, validate claim, commit after quorum."],
            ["6", "src/app/validator.js", "Independent recomputation and ACCEPT/REJECT."],
            ["7", "src/app/aggregator.js", "Idempotent aggregation."],
            ["8", "src/sidecar/index.js", "Proxy, metrics, retries and circuit breaker."],
            ["9", "outputs/latest.json", "Show the evidence: cluster, partitions, result, metrics."],
        ],
    )

    heading(doc, "16. 15-20 Minute Presentation Plan")
    add_doc_table(
        doc,
        ["Minute", "Slide(s)", "Speaker focus"],
        [
            ["0-1", "1", "Introduce the problem and objective."],
            ["1-3", "2-3", "Explain use case and requirements."],
            ["3-5", "4-5", "Show architecture and sidecar pattern."],
            ["5-8", "6-8", "Walk through job flow, partitioning and parsing."],
            ["8-11", "9-10", "Explain validation quorum and aggregation idempotency."],
            ["11-13", "11", "Discuss fault tolerance."],
            ["13-15", "12-13", "Show live demo command and output table."],
            ["15-17", "14", "Explain output JSON evidence."],
            ["17-19", "15", "Summarize scalability and consistency."],
            ["19-20", "16", "Close with viva questions."],
        ],
    )

    heading(doc, "17. Common Questions and Answers")
    add_doc_table(
        doc,
        ["Question", "Short answer"],
        [
            ["Why sidecars?", "To centralize logging, retries, circuit breaking, metrics and communication abstraction."],
            ["Why line-range partitioning?", "It is simple, deterministic and balances load for file-based logs."],
            ["How are new nodes handled?", "They register with the coordinator; the next job uses the updated snapshot."],
            ["How are failures detected?", "Heartbeats and sidecar-level request failures."],
            ["How is correctness checked?", "Validators independently recompute mapper results and vote."],
            ["What is quorum?", "floor(numberOfValidators / 2) + 1 accepts are required."],
            ["Why eventual global consistency?", "Final counts appear after all validated partitions arrive."],
            ["Why no duplicate count?", "Aggregator uses jobId:partitionId:quorumToken as an idempotency key."],
            ["Can it scale?", "Yes, add more mappers and validators; mappers/validators are stateless."],
            ["What file proves the output?", "outputs/latest.json contains result, partitions, validation rule and sidecar metrics."],
        ],
    )

    doc.save(TUTORIAL_OUT)


def add_slide(prs, title, bullets=None, subtitle=None, note=None, layout=1):
    slide = prs.slides.add_slide(prs.slide_layouts[layout])
    if layout == 0:
        slide.shapes.title.text = title
        slide.placeholders[1].text = subtitle or ""
    else:
        slide.shapes.title.text = title
        body = slide.placeholders[1].text_frame
        body.clear()
        for i, item in enumerate(bullets or []):
            p = body.paragraphs[0] if i == 0 else body.add_paragraph()
            p.text = item
            p.font.size = PptPt(22 if len(item) < 80 else 18)
            p.level = 0
    if note:
        left = PptInches(0.4)
        top = PptInches(6.65)
        width = PptInches(12.5)
        height = PptInches(0.45)
        box = slide.shapes.add_textbox(left, top, width, height)
        tf = box.text_frame
        tf.text = "Speaker cue: " + note
        tf.paragraphs[0].font.size = PptPt(10)
        tf.paragraphs[0].font.italic = True
        tf.paragraphs[0].font.color.rgb = PptRGBColor(90, 90, 90)
    return slide


def add_footer(slide, text):
    box = slide.shapes.add_textbox(PptInches(0.35), PptInches(7.08), PptInches(12.6), PptInches(0.22))
    p = box.text_frame.paragraphs[0]
    p.text = text
    p.font.size = PptPt(8)
    p.font.color.rgb = PptRGBColor(110, 110, 110)
    p.alignment = PP_ALIGN.RIGHT


def add_diagram_box(slide, x, y, w, h, text, fill=(217, 234, 247)):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        PptInches(x),
        PptInches(y),
        PptInches(w),
        PptInches(h),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = PptRGBColor(*fill)
    shape.line.color.rgb = PptRGBColor(31, 56, 100)
    tf = shape.text_frame
    tf.text = text
    tf.paragraphs[0].font.size = PptPt(16)
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    return shape


def make_slides():
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)

    slide = add_slide(
        prs,
        TITLE,
        subtitle=f"Teaching presentation | SE5090 | {INDEX}\n15-20 minute slide set",
        layout=0,
    )
    add_footer(slide, "Distributed Log System")

    slides = [
        (
            "1. What Problem Are We Solving?",
            [
                "Large systems generate thousands or millions of log lines.",
                "We need final counts grouped by severity: INFO, DEBUG, WARNING, ERROR, CRITICAL.",
                "Doing it in one process is slower and less fault tolerant.",
                "This project distributes the work and validates results before aggregation.",
            ],
            "Start with the business reason before the code.",
        ),
        (
            "2. Assignment Requirements Covered",
            [
                "Same codebase, different runtime roles.",
                "Separate OS processes for nodes and sidecars.",
                "Dynamic cluster joining through coordinator registration.",
                "Work distribution, validation quorum and final aggregation.",
                "Sidecar logging, metrics, retries, circuit breaking and communication abstraction.",
            ],
            "Map the implementation to the marking criteria.",
        ),
        (
            "3. System Roles",
            [
                "Coordinator: registry, heartbeat, partitioning, dispatch, output JSON.",
                "Mapper: parse partition, count severity, request validation.",
                "Validator: independently recompute and ACCEPT/REJECT.",
                "Aggregator: combine validated counts with idempotency.",
                "Sidecar: communication assistant for every node.",
            ],
            "Use the classroom analogy from the tutorial if needed.",
        ),
    ]
    for title, items, note in slides:
        s = add_slide(prs, title, items, note=note)
        add_footer(s, "SE5090 Distributed Log System")

    slide = add_slide(prs, "4. Architecture at a Glance", [], note="Explain app plus sidecar pairs.")
    add_diagram_box(slide, 0.7, 1.25, 2.2, 0.8, "Operator")
    add_diagram_box(slide, 4.8, 1.25, 3.1, 0.8, "Coordinator\n+ Sidecar")
    add_diagram_box(slide, 0.7, 3.0, 2.25, 0.8, "Mapper-1\n+ Sidecar")
    add_diagram_box(slide, 3.3, 3.0, 2.25, 0.8, "Mapper-2\n+ Sidecar")
    add_diagram_box(slide, 5.9, 3.0, 2.25, 0.8, "Validator-1\n+ Sidecar")
    add_diagram_box(slide, 8.5, 3.0, 2.25, 0.8, "Validator-2\n+ Sidecar")
    add_diagram_box(slide, 5.2, 5.0, 3.2, 0.8, "Aggregator\n+ Sidecar")
    add_diagram_box(slide, 9.4, 5.0, 2.8, 0.8, "outputs/latest.json", (232, 245, 233))
    for text, x, y in [
        ("POST /jobs", 3.1, 1.45),
        ("partitions", 2.6, 2.45),
        ("verify", 6.1, 4.0),
        ("commit", 5.3, 4.55),
        ("write", 8.7, 5.25),
    ]:
        box = slide.shapes.add_textbox(PptInches(x), PptInches(y), PptInches(1.8), PptInches(0.3))
        box.text_frame.text = text
        box.text_frame.paragraphs[0].font.size = PptPt(12)
    add_footer(slide, "SE5090 Distributed Log System")

    more_slides = [
        (
            "5. One-command Demo",
            [
                "Command: npm run demo:start",
                "Starts coordinator, aggregator, 2 validators and 2 mappers.",
                "Starts one sidecar for every node.",
                "Submits logs/HealthApp_2k.log automatically.",
                "Prints final table and writes outputs/<jobId>.json.",
            ],
            "Emphasize that multiple terminals are optional only.",
        ),
        (
            "6. Work Distribution",
            [
                "Input file: HealthApp_2k.log with 2000 lines.",
                "Mapper count: 2.",
                "base = ceil(2000 / 2) = 1000.",
                "Partition 0: lines 1-1000 -> mapper-1.",
                "Partition 1: lines 1001-2000 -> mapper-2.",
            ],
            "This is simple, deterministic and easy to explain.",
        ),
        (
            "7. Severity Classification",
            [
                "Pass 1: explicit tokens such as INFO, DEBUG, WARNING, ERROR, CRITICAL.",
                "Pass 2: heuristic inference for application logs without explicit tokens.",
                "ERROR examples: exception, error, fail, denied.",
                "DEBUG examples: lifecycle events, getXxx, setXxx, calculateXxx.",
                "Unmatched non-empty lines become INFO.",
            ],
            "Mention HealthApp has no explicit severity tokens.",
        ),
        (
            "8. Validation Quorum",
            [
                "Mapper result is not trusted immediately.",
                "Validators independently parse the same artifact.",
                "Accept only if recomputed counts match mapper claim.",
                "quorumNeeded = floor(numberOfValidators / 2) + 1.",
                "For 2 validators, both must accept.",
            ],
            "This is the correctness argument.",
        ),
        (
            "9. Aggregation and Idempotency",
            [
                "Aggregator receives only validated partition results.",
                "Counts are added severity by severity.",
                "Duplicate commits are ignored.",
                "Idempotency key: jobId:partitionId:quorumToken.",
                "This makes sidecar retries safe.",
            ],
            "Connect retries to idempotency.",
        ),
        (
            "10. Sidecar Responsibilities",
            [
                "Encapsulates all inter-node HTTP communication.",
                "Logs inbound and outbound requests with request IDs and latency.",
                "Collects /sidecar/metrics.",
                "Retries transient failures with p-retry.",
                "Protects peers with opossum circuit breaker.",
            ],
            "The sidecar is the key distributed-systems pattern.",
        ),
        (
            "11. Fault Tolerance",
            [
                "Heartbeat detects missing nodes.",
                "Sidecar retries handle transient errors.",
                "Circuit breaker handles repeated failures.",
                "Validator quorum catches incorrect mapper output.",
                "Aggregator idempotency prevents duplicate counting.",
            ],
            "Explain failure cases instead of only happy path.",
        ),
    ]
    for title, items, note in more_slides:
        s = add_slide(prs, title, items, note=note)
        add_footer(s, "SE5090 Distributed Log System")

    slide = add_slide(prs, "12. Demo Result", [], note="Show this after running the command.")
    rows = result_rows()
    x, y = 1.25, 1.45
    headers = ["Severity", "Final Count", "Unique Messages"]
    col_w = [3.2, 2.4, 3.0]
    for i, h in enumerate(headers):
        add_diagram_box(slide, x + sum(col_w[:i]), y, col_w[i], 0.55, h, (31, 56, 100))
    for r_i, row in enumerate(rows):
        for c_i, val in enumerate(row):
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                PptInches(x + sum(col_w[:c_i])),
                PptInches(y + 0.55 + r_i * 0.5),
                PptInches(col_w[c_i]),
                PptInches(0.5),
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = PptRGBColor(245, 248, 250)
            shape.line.color.rgb = PptRGBColor(180, 190, 200)
            shape.text_frame.text = val
            shape.text_frame.paragraphs[0].font.size = PptPt(16)
    total = RUN.get("result", {}).get("totalCounted", 2000)
    t = slide.shapes.add_textbox(PptInches(1.25), PptInches(5.0), PptInches(10), PptInches(0.6))
    t.text_frame.text = f"Total counted: {total} lines | Output file: outputs/latest.json"
    t.text_frame.paragraphs[0].font.size = PptPt(20)
    t.text_frame.paragraphs[0].font.bold = True
    add_footer(slide, "SE5090 Distributed Log System")

    closing = [
        (
            "13. What Is Inside outputs/latest.json?",
            [
                "jobId, status, timestamps and duration.",
                "Input log file path and line count.",
                "Cluster snapshot: mappers, validators and aggregator.",
                "Partition plan and mapper assignment.",
                "Validation rule and aggregation idempotency.",
                "Final result table and sidecar metrics.",
            ],
            "Use the JSON file as evidence during questions.",
        ),
        (
            "14. Scalability and Consistency",
            [
                "Add mappers to split work into smaller partitions.",
                "Add validators to improve fault tolerance.",
                "Mappers and validators are stateless across jobs.",
                "Per-partition consistency is strong through quorum.",
                "Final aggregation is eventual until all partitions arrive.",
            ],
            "This slide answers design trade-off questions.",
        ),
        (
            "15. 20-second Summary",
            [
                "A single command starts the distributed cluster.",
                "Coordinator partitions the log file.",
                "Mappers count severity levels.",
                "Validators independently verify results.",
                "Aggregator produces an idempotent final table.",
                "Sidecars provide observability and resilience.",
            ],
            "Close confidently and invite questions.",
        ),
        (
            "16. Likely Viva Questions",
            [
                "Why use a sidecar instead of direct HTTP calls?",
                "How does the quorum rule work?",
                "What happens if a mapper or validator fails?",
                "Why is aggregation idempotent?",
                "How would this scale to real distributed machines?",
            ],
            "Use this as the Q&A landing slide.",
        ),
    ]
    for title, items, note in closing:
        s = add_slide(prs, title, items, note=note)
        add_footer(s, "SE5090 Distributed Log System")

    prs.save(SLIDES_OUT)


if __name__ == "__main__":
    make_tutorial()
    make_slides()
    print(f"Wrote tutorial: {TUTORIAL_OUT}")
    print(f"Wrote slides:   {SLIDES_OUT}")
