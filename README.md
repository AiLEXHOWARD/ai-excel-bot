# ai-excel-bot
Offline natural language system for executing commands against live Excel workbooks.

AI Excel Bot — Natural Language Control for Live Excel Workbooks
Overview
The AI Excel Bot is a fully offline natural language system that enables direct manipulation of live Excel workbooks using plain English commands. It runs entirely on the user’s machine, has no external API dependencies, and operates against active Excel sessions in real time.
The system is designed for reliability, determinism, and safety when operating on production spreadsheets. Commands are parsed, validated, and executed through a multi-layer pipeline that prioritizes explicit intent, controlled execution, and observable behavior.
________________________________________
What the System Does
Users issue commands such as:
•	“Show employees making over 100k”
•	“Sort by salary descending”
•	“Group by department”
The system interprets each command, determines the intended operation, and applies the result directly to the active Excel worksheet.
From an engineering standpoint, the system:
•	Translates natural language into structured execution plans
•	Resolves user-facing language against actual Excel headers
•	Executes operations through COM-based Excel automation
•	Updates live worksheets without duplicating files
•	Records diagnostics across all execution stages
________________________________________
End-to-End Interaction Flow
Excel Ribbon Button
→ VBA Macro
→ Electron Launcher
→ Uvicorn Server
→ FastAPI
→ NLP Pipeline
→ Orchestration
→ Core Logic
→ Excel COM
→ Live Workbook Update
1.	A custom Excel ribbon button initiates the workflow
2.	A VBA macro launches the desktop interface with workbook context
3.	An Electron launcher starts the local server and command UI
4.	FastAPI receives the command via a unified processing route
5.	The NLP layer extracts intent and parameters
6.	Orchestration coordinates execution boundaries
7.	Core logic applies validated operations
8.	Excel COM updates the active worksheet in place
Results appear immediately in Excel.
________________________________________
Architecture Overview
At a high level, the system separates language understanding from execution:
Macro → API → NLP → Orchestration → Core Logic → Excel
Each layer has a single responsibility and no hidden cross-dependencies.
________________________________________
Project Structure
•	infrastructure/
Server startup and lifecycle control
•	middleware/
FastAPI routes and request handling
•	nlp/
Natural language processing pipeline
(intent detection, parameter extraction, column resolution)
•	orchestration/
Execution coordination and flow control
•	core_logic/
Filtering, sorting, grouping, and aggregation logic
•	excel_io/
COM-based Excel automation and workbook interaction
•	logs/
Centralized diagnostics and error analysis
•	tests/
Unit, integration, and full pipeline validation
________________________________________
Excel Automation Model
The system operates directly against active Excel workbooks using the Windows COM interface.
Key characteristics:
•	No intermediate file copies
•	No detached DataFrame-only workflows
•	Header-aware operations
•	Safe reset of filters and sort states
•	Immediate visual feedback in Excel
This approach allows the system to behave as a control layer over Excel rather than a file transformation tool.
________________________________________
Command Processing Interface
All command handling is routed through a single API endpoint:
POST /process-command
This endpoint unifies:
•	Language parsing
•	Validation
•	Execution
•	Error handling
The API is designed to remain stable even as internal NLP logic evolves.
________________________________________
Observability and Diagnostics
Logging is treated as a first-class system concern.
•	Centralized logging configuration across all layers
•	Execution tracing from command intake to Excel write-back
•	Structured error summaries for rapid diagnosis
•	Optional verbose output during development and testing
Failures can be analyzed without attaching debuggers or rerunning Excel.
________________________________________
Test Coverage
The project includes:
•	Full pipeline execution tests
•	Excel I/O validation under live COM constraints
•	Regression coverage for NLP, orchestration, and execution layers
Tests are designed to validate behavior, not just function output.
________________________________________
Design Constraints
The system is intentionally built with the following constraints:
•	Offline-first execution
•	Deterministic command handling
•	Explicit execution boundaries
•	Live workbook safety
•	Observable failure modes
These constraints guide both architecture and implementation decisions.
________________________________________
Current Limitations
•	Windows-only (Excel COM dependency)
•	Single active workbook at a time
•	English-language command patterns
•	Rule-based NLP (no LLM dependency)
________________________________________
License and IP
Source code is intentionally curated.
This repository focuses on system architecture, execution flow, and engineering decisions without exposing proprietary NLP logic or internal heuristics.
