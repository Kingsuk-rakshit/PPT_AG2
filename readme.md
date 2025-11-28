# AGENTIC PPT CREATOR

A small CLI app that turns a topic into a finished PowerPoint deck using AG2 agents, a Groq LLM, python-pptx, and Pexels images.

## Features

- Planner agent creates the full slide plan (title, bullets, image queries) as JSON.
- Images are auto-fetched from Pexels for each slide.
- Coder agent generates and runs python-pptx code to build a .pptx in ppt_output.
- Optional feedback loop to refine slides and regenerate the deck.
