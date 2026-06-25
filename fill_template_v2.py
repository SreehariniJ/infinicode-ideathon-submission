import os
import pptx
from pptx.util import Inches
import comtypes.client

template_path = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\[IDEATHON] Track 1 Submission Template.pptx"
output_pptx = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\InfiniCode_Ideathon_Submission.pptx"
output_pdf = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\InfiniCode_Ideathon_Submission.pdf"

prs = pptx.Presentation(template_path)

replacements = {
    "Team Name :": "Team Name: InfiniCode",
    "Team Members :": "Team Members:\nSREEHARINI J (Leader) — sreeharinij@gmail.com\nSREEKUMAR M — sreekumarmanikathnair@gmail.com\nSreya S — sreyasuresh19185@gmail.com\nSreejisha M Gupta — sreejishamgupta@gmail.com",
    "Problem Statement :": "Problem Statement: Challenge 1 — Build an AI System for Developers, Engineers, and Technical Builders",
    
    # Slide 5
    "What problem are you solving? Who experiences this problem? Why is the current approach insufficient": 
    "Problem: Developers spend 40–60% of their time on non-coding tasks — reading tickets, context gathering, debugging across services, writing boilerplate, and context-switching between tools.\n\n"
    "Who experiences it: Software engineers and full-stack developers at product companies working in complex, multi-service codebases.\n\n"
    "Why current approach fails: Existing AI tools like Copilot are reactive autocomplete assistants. They do not understand project context, do not coordinate across tasks, and cannot act autonomously on a developer's behalf.",
    "Questions": "", # Clear "Questions" placeholder if it exists

    # Slide 6
    "Why is this an important opportunity? What future state are you enabling?": 
    "Opportunity: The global developer productivity tools market is $15B+. AI-native autonomous agents that reduce friction in engineering workflows represent the next paradigm shift after IDEs and CI/CD.\n\n"
    "Vision: A world where every developer has a virtual Principal Engineer co-piloting their work — one that understands context, orchestrates tasks, and gets things done autonomously.",

    # Slide 7
    "What is your proposed solution? What makes it AI-native rather than AI-assisted? Which existing Redr":
    "Solution: DevAgent is an autonomous AI system integrated into the developer's IDE and ticket tracker. It reads a GitHub issue or Jira ticket, plans the implementation, writes code, runs tests, interprets failures, and iterates — all with one-click human approval at each stage.\n\n"
    "AI-native, not AI-assisted: It does not wait for prompts. It proactively monitors assigned tickets, suggests next actions, and can execute multi-step tasks end to end.\n\n"
    "Redrob integration: DevAgent leverages Redrob's AI OS for candidate skill assessment signals to match the right developer to the right task, and uses Redrob's LLM infrastructure for sub-50ms inference on code generation and debugging tasks.",

    # Slide 8
    "How does a user interact with the solution? How does information flow through the process? Where doe":
    "1. Developer is assigned a ticket in Jira/GitHub\n"
    "2. DevAgent reads ticket, fetches relevant codebase context\n"
    "3. DevAgent proposes an implementation plan (developer approves in one click)\n"
    "4. DevAgent writes code, runs tests, catches failures\n"
    "5. DevAgent auto-fixes errors and flags unresolvable blockers\n"
    "6. Developer reviews final diff and merges.",

    # Slide 9
    "Where does AI intervene? How are decisions made? How do agents/models/reasoning systems interact?":
    "AI intervenes at: ticket parsing, context retrieval, code generation, test interpretation, error debugging, and blocker escalation.\n\n"
    "Decision flow: Ticket → Intent classifier → RAG context retrieval from codebase → Code generation LLM → Test runner → Failure analysis agent → Human approval gate → Commit.\n\n"
    "Multi-model coordination: A planner model decomposes the task; a code generation model writes the solution; a critic model reviews for correctness and security.",

    # Slide 10
    "What components make up the system? How do services interact? Which Redrob systems, workflows, or se":
    "Components: IDE Plugin, Task Orchestrator, RAG Pipeline (codebase index), Multi-model LLM router, Test execution sandbox, Human-in-the-loop approval layer.\n\n"
    "Services interact via async message queues with each agent posting results to a central state store.\n\n"
    "Redrob systems leveraged: Redrob LLM inference engine for low-latency code generation, Redrob's signal layer for developer skill profiling.",

    # Slide 11
    "What data powers the solution? How is context retrieved, stored, or utilized? How does existing Redr":
    "Data: Codebase (AST-indexed), ticket history, PR comments, test logs, developer preferences.\n\n"
    "Context retrieval: Hybrid semantic + BM25 search over the codebase index; recent ticket context injected into every LLM prompt.\n\n"
    "Redrob context: Redrob's behavioral signals (response rate, coding assessment scores) are used to personalize DevAgent's communication style and escalation thresholds per developer.",

    # Slide 12
    "How would this be implemented? How does the system scale? What technical challenges exist?":
    "Implementation: IDE plugin (VS Code extension) + backend microservices on AWS Lambda. RAG index built with FAISS. LLM routing via Redrob's inference API.\n\n"
    "Scalability: Stateless agent workers scale horizontally; codebase index is per-repo and cached on S3.\n\n"
    "Technical challenges: Long-context faithfulness in multi-file edits, latency of test execution loops, safe sandbox isolation.",

    # Slide 13
    "Which existing Redrob capabilities are being leveraged? What new capability does your solution intro":
    "Existing Redrob capabilities leveraged: LLM inference engine, developer skill signals, hiring and assessment data.\n\n"
    "New capability introduced: Autonomous task execution layer — Redrob becomes not just a hiring OS but a developer productivity OS.\n\n"
    "Ecosystem strengthening: DevAgent creates a continuous loop — Redrob assesses developers, matches them to roles, then actively helps them perform better in those roles.\n\n"
    "Future opportunities: Redrob can offer 'AI-augmented team performance' as a product to enterprise clients.",

    # Slide 14
    "What measurable outcomes are expected? How will success be tracked? What value is created for users":
    "Expected outcomes: 35% reduction in time-to-PR for assigned tickets; 50% reduction in context-switching events per day.\n\n"
    "Tracking: Weekly active usage, PR cycle time, test pass rate on first generation, developer NPS.\n\n"
    "Value created: Developers ship faster with less burnout; Redrob becomes a platform developers choose to stay on, not just get hired through.",

    # Slide 15
    "How could this evolve over 23 years? What future capabilities can be unlocked? What broader vision":
    "Year 1: VS Code plugin, single-repo support, Jira + GitHub integration.\n"
    "Year 2: Multi-repo reasoning, team-level coordination agents, voice interface for standup summaries.\n"
    "Year 3: Fully autonomous sprint execution with human approval gates only at PR merge; DevAgent learns from each developer's style and becomes personalized.",
    "How could this evolve over 2": # Handle the weird character from template inspection
    "Year 1: VS Code plugin, single-repo support, Jira + GitHub integration.\n"
    "Year 2: Multi-repo reasoning, team-level coordination agents, voice interface for standup summaries.\n"
    "Year 3: Fully autonomous sprint execution with human approval gates only at PR merge; DevAgent learns from each developer's style and becomes personalized."
}

# Apply text replacements
for slide_idx, slide in enumerate(prs.slides):
    if slide_idx == 15: # Slide 16
        # Check if it has any text boxes, if so append Thank you. Or just add a text box.
        # It's an empty slide, or we can just add a textbox.
        txBox = slide.shapes.add_textbox(Inches(2), Inches(3), Inches(6), Inches(1))
        tf = txBox.text_frame
        tf.text = "Thank you — Team InfiniCode"

    for shape in slide.shapes:
        if shape.has_text_frame:
            orig_text = shape.text.replace('\n', ' ').replace('\r', '').strip()
            # print(f"Checking text: {orig_text[:50]}")
            
            # Simple substring matching
            for key, val in replacements.items():
                if key in orig_text:
                    shape.text = val
                    break
            
            # Additional cleanup of "Questions" and "Mandatory Visual" texts
            if "Questions" == orig_text or "Questions" in shape.text:
                if "Where does AI intervene" not in orig_text and "Questions" in orig_text:
                    shape.text = ""
            if "Mandatory Visual" in orig_text:
                shape.text = ""
            if "Workflow Diagram" in orig_text and len(orig_text) < 20:
                shape.text = ""
            if "AI Flow Diagram" in orig_text and len(orig_text) < 20:
                shape.text = ""
            if "Architecture Diagram" in orig_text and len(orig_text) < 25:
                shape.text = ""
            if "Data Flow Diagram" in orig_text and len(orig_text) < 25:
                shape.text = ""
            if "Ecosystem Integration Diagram" in orig_text and len(orig_text) < 35:
                shape.text = ""


# Now embed the images
# We will use Inches(0.5) for left/top and scale them appropriately.
# Slide 8 (index 7) -> workflow
prs.slides[7].shapes.add_picture(r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\workflow_diagram_1782395238947.png", Inches(4.5), Inches(2), width=Inches(5))
# Slide 9 (index 8) -> AI logic
prs.slides[8].shapes.add_picture(r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\ai_decision_flow_1782395252509.png", Inches(4.5), Inches(2), width=Inches(5))
# Slide 10 (index 9) -> System Arch
prs.slides[9].shapes.add_picture(r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\system_architecture_1782395266720.png", Inches(4.5), Inches(2), width=Inches(5))
# Slide 11 (index 10) -> Data Flow
prs.slides[10].shapes.add_picture(r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\data_flow_1782395280015.png", Inches(4.5), Inches(2), width=Inches(5))
# Slide 13 (index 12) -> Ecosystem
prs.slides[12].shapes.add_picture(r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\ecosystem_integration_1782395291512.png", Inches(4.5), Inches(2), width=Inches(5))

prs.save(output_pptx)
print(f"Saved PPTX to {output_pptx}")

try:
    print("Converting to PDF...")
    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    powerpoint.Visible = 1
    deck = powerpoint.Presentations.Open(os.path.abspath(output_pptx))
    deck.SaveAs(os.path.abspath(output_pdf), 32) # 32 is PDF
    deck.Close()
    powerpoint.Quit()
    print(f"Saved PDF to {output_pdf}")
except Exception as e:
    print("Error during PDF conversion:", e)
