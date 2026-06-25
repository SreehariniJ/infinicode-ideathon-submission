import os
import pptx
from pptx.util import Inches
import comtypes.client

template_path = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\[IDEATHON] Track 1 Submission Template.pptx"
output_pptx = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\InfiniCode_Submission.pptx"
output_pdf = r"C:\Users\Sreeharini\OneDrive\Documents\Ideathon\InfiniCode_Submission.pdf"
image_path = r"C:\Users\Sreeharini\.gemini\antigravity-ide\brain\2af0abf2-38b4-4db5-ba0e-d2c8714908ba\devagent_ui_mockup_1782394929755.png"

prs = pptx.Presentation(template_path)

replacements = {
    "Team Name :": "Team Name : InfiniCode",
    "Team Members :": "Team Members :\nSREEKUMAR M\nSreya S\nsreejisha m gupta\nSREEHARINI J (Leader)",
    "Problem Statement :": "Problem Statement :\nChallenge 1 — Build an AI System For: Developers, Engineers, Technical Builders. We are building 'DevAgent', an autonomous AI-native development system.",
    "What problem are you solving? Who experiences this problem? Why is the current approach insufficient": "Developers spend 40% of their time on context gathering, debugging CI failures, and writing boilerplate. The current approach relies on reactive AI assistants that require constant human prompting, which is insufficient for deep repo-wide problems.",
    "Why is this an important opportunity? What future state are you enabling?": "Transforming the developer workflow from 'prompt-driven' to 'goal-driven' enables a 10x increase in engineering velocity. We envision a future where developers act as reviewers, while AI agents handle implementation, testing, and CI/CD pipelines.",
    "What is your proposed solution? What makes it AI-native rather than AI-assisted? Which existing Redr": "DevAgent is an autonomous multi-agent system (Planner, Coder, Tester) that resolves tickets end-to-end. It is AI-native because it operates independently within the CI/CD pipeline and IDE, rather than waiting for human prompts.",
    "How does a user interact with the solution? How does information flow through the process? Where doe": "1. Developer assigns a ticket.\n2. DevAgent reads the codebase & formulates a plan.\n3. DevAgent writes code & runs tests.\n4. DevAgent self-heals test failures.\n5. DevAgent raises a PR for human review.",
    "Where does AI intervene? How are decisions made? How do agents/models/reasoning systems interact?": "AI intervenes automatically upon ticket assignment. An LLM Planner breaks down tickets, a Coder agent generates code, and a Tester reads error logs to iteratively fix issues. A reflection agent reviews code quality.",
    "What components make up the system? How do services interact? Which Redrob systems, workflows, or se": "Components: Context Retriever (Vector DB), Agent Orchestrator, IDE Extension, CI/CD Webhooks, and GitHub/GitLab Integrations.",
    "What data powers the solution? How is context retrieved, stored, or utilized? How does existing Redr": "The system indexes git repositories, documentation, and historical PRs. Context is retrieved via semantic search and graph-based code structure mapping to understand dependencies.",
    "How would this be implemented? How does the system scale? What technical challenges exist?": "Implemented as a set of scalable containerized microservices using LangChain/LlamaIndex. It scales horizontally across developer environments. Main technical challenges involve hallucination management and secure sandboxed execution.",
    "Which existing Redrob capabilities are being leveraged? What new capability does your solution intro": "DevAgent extends Redrob's ecosystem by integrating deeply into existing developer dashboards, enabling seamless handover and communication between AI agents and human engineers.",
    "What measurable outcomes are expected? How will success be tracked? What value is created for users": "Expected: 40% reduction in time-to-merge, 30% increase in test coverage, and a significant reduction in human context-switching.",
    "How could this evolve over 2": "Over 2-3 years, DevAgent will evolve into a fully autonomous system capable of complete feature architecture and implementation across multiple microservices, acting as a virtual Principal Engineer."
}

for slide in prs.slides:
    for shape in slide.shapes:
        if shape.has_text_frame:
            for key, val in replacements.items():
                if key in shape.text.replace('\n', ' '):
                    shape.text = val

# Insert image mockup to slide 7 (index 6)
slide_7 = prs.slides[6]
slide_7.shapes.add_picture(image_path, Inches(5), Inches(3), width=Inches(4.5))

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
