from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE
from pathlib import Path

OUT = Path('outbound_caller_interview_guide.docx')
NAVY, BLUE, PALE_GRAY, DARK, GRAY = '17365D', '2F75B5', 'F3F5F7', '1F2933', '5B6573'

def shade(cell, fill):
    p = cell._tc.get_or_add_tcPr(); e = p.find(qn('w:shd'))
    if e is None: e = OxmlElement('w:shd'); p.append(e)
    e.set(qn('w:fill'), fill)

def margins(cell):
    p = cell._tc.get_or_add_tcPr(); m = p.first_child_found_in('w:tcMar')
    if m is None: m = OxmlElement('w:tcMar'); p.append(m)
    for n in ('top','start','bottom','end'):
        e = OxmlElement('w:'+n); e.set(qn('w:w'), '120'); e.set(qn('w:type'), 'dxa'); m.append(e)

def borders(table):
    p = table._tbl.tblPr; b = p.first_child_found_in('w:tblBorders')
    if b is None: b = OxmlElement('w:tblBorders'); p.append(b)
    for n in ('top','left','bottom','right','insideH','insideV'):
        e = OxmlElement('w:'+n); e.set(qn('w:val'),'single'); e.set(qn('w:sz'),'6'); e.set(qn('w:color'),'D9D9D9'); b.append(e)

def repeat_header(row):
    p = row._tr.get_or_add_trPr(); e = OxmlElement('w:tblHeader'); e.set(qn('w:val'),'true'); p.append(e)

def keep_next(p):
    p._p.get_or_add_pPr().append(OxmlElement('w:keepNext'))

def bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet' if level == 0 else 'List Bullet 2'); p.paragraph_format.space_after = Pt(3); p.add_run(text); return p

def number(doc, text):
    p = doc.add_paragraph(style='List Number'); p.paragraph_format.space_after = Pt(3); p.add_run(text); return p

def code(doc, text):
    p = doc.add_paragraph(style='Code'); p.paragraph_format.left_indent = Inches(.25); p.paragraph_format.space_after = Pt(7); p.add_run(text); return p

def table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers)); t.alignment = WD_TABLE_ALIGNMENT.CENTER; borders(t); repeat_header(t.rows[0])
    for i, h in enumerate(headers):
        c=t.rows[0].cells[i]; shade(c,NAVY); margins(c); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        r=c.paragraphs[0].add_run(h); r.bold=True; r.font.size=Pt(9); r.font.color.rgb=RGBColor(255,255,255)
    for ri, row in enumerate(rows):
        cells=t.add_row().cells
        for i, value in enumerate(row):
            c=cells[i]; margins(c); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if ri%2: shade(c,PALE_GRAY)
            p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.02
            r=p.add_run(str(value)); r.font.size=Pt(8.7); r.font.color.rgb=RGBColor.from_string(DARK)
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    doc.add_paragraph().paragraph_format.space_after=Pt(1)
    return t

doc=Document(); sec=doc.sections[0]
sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65); sec.left_margin=Inches(.75); sec.right_margin=Inches(.75)
styles=doc.styles
styles['Normal'].font.name='Aptos'; styles['Normal'].font.size=Pt(10.5); styles['Normal'].font.color.rgb=RGBColor.from_string(DARK); styles['Normal'].paragraph_format.space_after=Pt(6); styles['Normal'].paragraph_format.line_spacing=1.08
for name,size in [('Title',26),('Heading 1',16),('Heading 2',12.5),('Heading 3',10.8)]:
    s=styles[name]; s.font.name='Aptos Display'; s.font.size=Pt(size); s.font.bold=True; s.font.color.rgb=RGBColor(0,0,0); s.paragraph_format.space_before=Pt(13 if name=='Heading 1' else 8); s.paragraph_format.space_after=Pt(5)
styles.add_style('Code', WD_STYLE_TYPE.PARAGRAPH).font.name='Consolas'; styles['Code'].font.size=Pt(8.5); styles['Code'].font.color.rgb=RGBColor.from_string('243447')
for s in ['List Bullet','List Bullet 2','List Number']: styles[s].font.name='Aptos'; styles[s].font.size=Pt(10.2)
footer=sec.footer.paragraphs[0]; footer.text='Python Outbound Call Agent  |  Interview Preparation Guide'; footer.runs[0].font.size=Pt(8); footer.runs[0].font.color.rgb=RGBColor.from_string(GRAY)

# Cover
p=doc.add_paragraph(style='Title'); p.add_run('Python Outbound Call Agent')
p=doc.add_paragraph(); r=p.add_run('Technical Interview Preparation Guide'); r.bold=True; r.font.size=Pt(15); r.font.color.rgb=RGBColor.from_string(BLUE)
p=doc.add_paragraph('A code-grounded guide to explaining the architecture, runtime flow, design decisions, trade-offs, and next steps in the LiveKit SIP voice-agent project.'); p.runs[0].font.color.rgb=RGBColor.from_string(GRAY)
table(doc,['At a glance','Answer'],[
('Project type','Python worker for AI-powered outbound telephone calls'),('Primary entrypoint','agent.py'),('Core platform','LiveKit Agents + LiveKit SIP'),('Voice pipeline','Silero VAD, English turn detector, Deepgram STT, OpenAI GPT-4o, Cartesia TTS'),('Business flow','Confirm a dental appointment, offer availability, transfer to a human, or end the call'),('Best interview angle','LiveKit handles telephony and realtime media; agent tools own business side effects')],[1.6,5.6])
p=doc.add_paragraph(); r=p.add_run('How to use this guide'); r.bold=True; r.font.size=Pt(12)
for x in ['Read the 60-second explanation before the interview.','Use the runtime walkthrough to narrate the code from dispatch to hang-up.','Practice the question bank, especially the limitations and production-hardening answers.','Do not claim mocked behavior is production functionality; name the boundary and explain how you would replace it.']: bullet(doc,x)
doc.add_page_break()

doc.add_heading('1 Project Summary',1)
doc.add_paragraph('This repository is a focused example of an AI agent that places outbound calls through LiveKit SIP. A worker receives a dispatch containing a destination phone number and an optional transfer number, creates a LiveKit room session, dials the phone, and runs a voice conversation with the callee. The agent is instructed to confirm a dental appointment and can invoke tools when the conversation requires a business action.')
doc.add_paragraph('The design is intentionally small. There is no database, web API, frontend, test suite, or production scheduling service in the repository. Appointment details are hardcoded in the entrypoint and availability is simulated with a three-second delay. That makes the project useful as an integration example: it demonstrates the control flow and platform boundaries without pretending to be a complete clinic system.')
doc.add_heading('60 second interview explanation',2)
doc.add_paragraph('“This is a Python LiveKit Agents worker for outbound appointment-confirmation calls. A dispatch carries metadata such as the customer phone number and a human transfer number. The entrypoint connects to a LiveKit room, starts the voice session before dialing so the agent cannot miss the first utterance, and then creates a SIP participant with wait-until-answered semantics. The session combines VAD and turn detection with Deepgram speech-to-text, GPT-4o reasoning, and Cartesia text-to-speech, with Krisp telephony noise cancellation. The agent exposes tools for checking availability, confirming an appointment, transferring the caller, detecting voicemail, and ending the call. The example is demo-oriented: persistence, real availability, validation, retries, observability, and stronger privacy controls would be the next production steps.”')

doc.add_heading('2 Repository Map',1)
table(doc,['File','Role','Interview takeaway'],[
('agent.py','Entire runtime implementation: worker registration, call setup, voice session, tools, cleanup, and error handling.','Most discussion should center on this file and its orchestration order.'),('README.md','Setup instructions, required environment variables, and dispatch example.','Shows the intended operator workflow and feature scope.'),('requirements.txt','LiveKit, Agents plugins, noise cancellation, and dotenv dependencies.','Dependencies are version-ranged; runtime compatibility matters.'),('taskfile.yaml','Developer bootstrap and local dev commands for macOS, Linux, and Windows.','Encodes repeatable setup.'),('.env.example','Names required credentials and SIP trunk configuration.','Secrets are expected through environment variables, not source control.'),('renovate.json','Dependency update policy with automerge for minor, patch, pin, and digest updates.','Useful automation, but risky without tests and compatibility checks.')],[1.3,2.7,3.2])
doc.add_heading('Dependency roles',2)
table(doc,['Component','Purpose in this project'],[
('LiveKit Agents','Worker lifecycle, Agent/AgentSession abstractions, function tools, job context, and CLI modes.'),('LiveKit SIP','Creates the outbound participant and transfers an active SIP participant to a human number.'),('Silero VAD','Detects speech activity for turn handling.'),('EnglishModel','Turn detection model used by AgentSession.'),('Deepgram STT','Transcribes phone audio in the pipelined configuration.'),('OpenAI GPT-4o','Chooses responses and tool calls based on instructions and conversation.'),('Cartesia TTS','Synthesizes spoken responses.'),('Krisp telephony BVC','Suppresses background voice/noise for phone calls.'),('python-dotenv','Loads local development configuration from .env.local.')],[1.6,5.6])

doc.add_heading('3 Architecture and Runtime Flow',1)
doc.add_paragraph('The architecture has four cooperating boundaries: dispatch metadata, the LiveKit room and SIP participant, the realtime agent session, and business tools. The agent itself does not implement RTP, SIP signaling, or speech synthesis. It supplies instructions and tool methods while LiveKit coordinates the media session.')
table(doc,['Stage','What happens','Relevant code'],[
('1. Dispatch','The operator creates a new room and dispatches metadata containing phone_number and transfer_to.','README command; ctx.job.metadata'),('2. Connect','entrypoint connects the worker to the room and parses JSON metadata.','entrypoint(ctx)'),('3. Configure','OutboundCaller is created; AgentSession gets VAD, STT, LLM, TTS, and turn detection.','OutboundCaller; AgentSession(...)'),('4. Start first','session.start is launched as an asyncio task before dialing.','session_started = asyncio.create_task(...)'),('5. Dial','LiveKit SIP creates a participant and blocks until answered or failed.','create_sip_participant(... wait_until_answered=True)'),('6. Join','Worker waits for the participant, stores it on the agent, and enables transfer/hang-up tools.','ctx.wait_for_participant; set_participant'),('7. Converse','Agent listens, reasons, speaks, and may call a tool.','AgentSession + @function_tool'),('8. Finish','Call ends through user intent, voicemail, transfer, or failure; hangup deletes the room.','end_call; detected_answering_machine; transfer_call')],[1,4.3,1.9])
doc.add_heading('The key sequencing decision',2)
doc.add_paragraph('Starting the session before dialing is the most important orchestration detail. If the application dialed first and initialized the agent after answer, the callee could speak immediately and the system might miss the opening audio. The code creates session_started first, starts the SIP call second, and awaits the session task after the call is answered.')
code(doc,'session_started = asyncio.create_task(session.start(...))\n\nawait ctx.api.sip.create_sip_participant(..., wait_until_answered=True)\nawait session_started\nparticipant = await ctx.wait_for_participant(identity=participant_identity)')

doc.add_heading('4 Code Walkthrough',1)
doc.add_heading('Agent construction and prompt boundary',2)
doc.add_paragraph('OutboundCaller subclasses Agent and builds its instructions from the customer name and appointment time. It stores dial_info and a participant reference. This separates conversational policy from transport control: the model receives a role and goals, while Python methods perform side effects such as transfer, room deletion, or appointment confirmation.')
doc.add_paragraph('The prompt requires confirmation before a transfer and tells the assistant to allow the user to end the call. The tool docstrings reinforce when each tool should be used. Describe this as layered guardrails: natural-language instructions guide intent selection; Python tool implementations own the actual side effect.')
doc.add_heading('Tool behavior',2)
table(doc,['Tool','Trigger','Current implementation','Production concern'],[
('transfer_call','User asks for a human and confirms transfer.','Plays a pre-transfer message, calls transfer_sip_participant, hangs up on error.','Validate destination; add timeout/status; preserve audit context.'),('end_call','User wants to end the conversation.','Waits for current speech, then deletes the room.','Make cleanup idempotent and handle missing participant.'),('look_up_availability','User asks about alternatives.','Sleeps three seconds and returns 1pm, 2pm, 3pm.','Use a calendar service, timeout, retries, and timezone-aware data.'),('confirm_appointment','User is certain about date and time.','Logs request and returns a confirmation string.','Persist confirmation and make it idempotent.'),('detected_answering_machine','Voicemail greeting is heard.','Logs and deletes the room.','Define voicemail, recording, compliance, and callback policy.')],[1.45,1.9,2.45,1.4])
doc.add_heading('Telephony failure handling',2)
doc.add_paragraph('The outbound SIP call is wrapped in a try/except for api.TwirpError. The code logs the message plus SIP status metadata and calls ctx.shutdown(). This is useful because SIP failures need both application context and provider status. It is not yet a retry strategy: failures are not classified, outcomes are not persisted, and no upstream notification is sent.')
code(doc,'except api.TwirpError as e:\n    logger.error(f"error creating SIP participant: {e.message}, ...")\n    ctx.shutdown()')
doc.add_heading('Cleanup model',2)
doc.add_paragraph('hangup deletes the LiveKit room through the current JobContext. That gives the example a simple end-of-call mechanism and is reused by voicemail and failed transfer. Production cleanup should be idempotent, distinguish normal completion from failure, and persist an outcome before destroying transient session state.')

doc.add_heading('5 Interview Talking Points',1)
doc.add_heading('Why use tools instead of letting the LLM perform actions directly?',2)
doc.add_paragraph('The LLM can decide that an action is appropriate, but should not own the side effect. @function_tool methods define a narrow contract, accept typed parameters, log the action, and call the platform or business API. This creates a boundary for validation, authorization, retries, auditing, and testing.')
doc.add_heading('Why use both VAD and turn detection?',2)
doc.add_paragraph('VAD answers whether audio contains speech; turn detection helps infer when the speaker has finished a conversational turn. Together they can improve interruption and response timing. EnglishModel is language-specific, so multilingual support needs a different strategy.')
doc.add_heading('Pipeline models versus realtime speech-to-speech',2)
doc.add_paragraph('The active configuration is pipelined: STT converts speech to text, the LLM reasons over text, and TTS generates speech. The file also shows a RealtimeModel alternative. The pipeline is modular and easy to swap; speech-to-speech may reduce latency but can change control, observability, and tool behavior.')
doc.add_heading('How would you make this production-ready?',2)
for x in ['Move appointment and customer data behind a service interface; remove hardcoded Jayden and the fixed appointment time.','Validate dispatch metadata with a schema, normalize E.164 numbers, and reject unsafe transfer destinations.','Persist call lifecycle events and outcomes: dispatched, dialing, answered, voicemail, confirmed, transferred, failed, and ended.','Add bounded timeouts, transient-failure retries, backoff, and idempotency keys for dial and confirmation.','Add unit tests for tool contracts and cleanup, plus integration tests with mocked LiveKit/SIP APIs.','Add structured logs, metrics, trace IDs, latency measures, and alerting.','Define privacy/compliance controls for phone numbers, recordings, transcripts, consent, retention, and access.','Pin and verify dependency compatibility before automated updates merge.']: number(doc,x)

doc.add_heading('6 Risks and Honest Limitations',1)
table(doc,['Area','Evidence in repository','How to frame it'],[
('Data realism','name and appointment_time are hardcoded in entrypoint.','The example demonstrates orchestration; a real system injects data from a scheduling service.'),('Availability','Tool sleeps and returns three fixed times.','A stub that preserves the tool contract and simulates latency.'),('Persistence','No database or external business API.','Results are not durable; production needs an event and booking store.'),('Validation','Metadata is parsed directly from JSON and keys are indexed.','Add schema validation and safe defaults before trusting dispatch input.'),('Error handling','TwirpError is handled for dialing; tool failures are mostly absent.','Classify failures, return user-safe messages, and add retries/timeouts.'),('Testing','No tests are included.','Next task should be a mocked tool and lifecycle test suite.'),('Operations','Plain text logs; INFO level configured.','Add structured, redacted logs and metrics.'),('Dependency safety','Renovate automerges minor/patch/pin/digest updates.','Good maintenance automation, but it needs CI gates and rollback confidence.')],[1.25,3,3])

doc.add_heading('7 Likely Technical Questions and Strong Answers',1)
qa=[('Walk me through one call from dispatch to completion.','The CLI creates a room and dispatches metadata. entrypoint connects, parses metadata, builds Agent and AgentSession, starts the session before dialing, creates a SIP participant with wait_until_answered, waits for the participant, then stores it for tools. The session runs until a tool ends, transfers, detects voicemail, or an error shuts down.'),('What happens if the callee speaks immediately after answering?','The session is started before the SIP dial request, so listeners and the agent pipeline are ready before the call is answered.'),('How is transfer protected from accidental execution?','The prompt and docstring require confirmation. In production I would add server-side validation and authorization because prompt instructions are not a security boundary.'),('What is participant_identity?','It uses the phone number as identity so the worker can wait for the expected participant and pass that identity to transfer. I would use a generated non-PII identity in production.'),('Why is wait_until_answered true?','It simplifies sequencing by waiting until answered or failed. Production also needs a timeout and distinct ringing, busy, no-answer, and carrier outcomes.'),('What would you test first?','Metadata validation, tool preconditions, transfer success/failure, hang-up after speech, voicemail cleanup, TwirpError handling, and session-before-dial ordering.'),('What is the biggest reliability gap?','Actions are not durable or idempotent. A repeated tool call could confirm twice, while a process failure could lose the outcome. Add a call ID, persistent events, and idempotency keys.'),('How would you handle privacy?','Minimize phone-number exposure, redact logs, use a secret manager, define transcript/recording retention, limit access, obtain consent, and avoid raw phone numbers as identities.'),('How would you reduce latency?','Measure VAD, STT, LLM, and TTS first; tune endpointing, stream where supported, keep the session warm, and compare a realtime model if it meets control and compliance needs.'),('What does the RealtimeModel option imply?','Two choices sit behind AgentSession: modular STT/LLM/TTS or realtime speech-to-speech. Compare latency, tools, observability, cost, quality, and failures.')]
table(doc,['Question','Answer outline'],qa,[2,5.2])

doc.add_heading('8 Whiteboard Version',1)
doc.add_paragraph('Keep the diagram small and narrate ownership clearly:')
code(doc,'Operator / scheduler\n        |  dispatch: room + phone_number + transfer_to\n        v\nLiveKit worker (entrypoint)\n        |---- AgentSession: VAD + turn detection + STT + LLM + TTS\n        |---- Agent tools: availability / confirm / transfer / end / voicemail\n        v\nLiveKit room <----> SIP participant <----> customer phone\n        |\n        +---- transfer_sip_participant ----> human operator')
doc.add_paragraph('The important arrows are: dispatch metadata enters the worker; the worker starts the session before dialing; model decisions invoke tools; tools own side effects; cleanup deletes the room.')

doc.add_heading('9 Suggested Improvements by Priority',1)
table(doc,['Priority','Change','Why it matters'],[
('P0','Validate metadata and phone numbers; remove hardcoded data; add call IDs and structured redacted logs.','Prevents unsafe calls and makes incidents diagnosable.'),('P0','Persist lifecycle and business outcomes through an adapter.','Avoids lost confirmations and enables reporting/retries.'),('P1','Add timeouts and classified retries for dialing, tools, transfer, and cleanup.','Improves resilience without retrying permanent errors.'),('P1','Add unit and integration tests with mocked platform clients.','Creates a safety net for dependency and prompt/tool changes.'),('P1','Replace fixed availability with a timezone-aware scheduling service.','Makes core business behavior real and correct.'),('P2','Add metrics and traces for latency, answer rate, tool use, and outcomes.','Supports capacity planning and quality improvements.'),('P2','Add policy for voicemail, recordings, retention, and consent.','Moves telephony behavior toward compliance readiness.')],[.7,3.5,3])

doc.add_heading('10 Final Interview Checklist',1)
for x in ['I can explain the project in 60 seconds without reading from the code.','I can explain why session.start is initiated before SIP dialing.','I can name every tool and its side effect.','I can explain VAD, turn detection, STT, LLM, TTS, and noise cancellation.','I can distinguish what LiveKit provides from what the application provides.','I can identify at least five limitations visible in the repository.','I can propose a production plan covering validation, persistence, retries, tests, observability, and privacy.','I will call availability and appointment confirmation demo stubs, not completed integrations.']: bullet(doc,x)
doc.add_paragraph('Strong closing line: “The example proves the realtime telephony orchestration path. My next step would be to preserve that thin agent boundary while moving scheduling, validation, persistence, and operational controls into explicit services that can be tested independently.”')

for p in doc.paragraphs:
    if p.style.name.startswith('Heading') or p.style.name == 'Title': keep_next(p)
doc.core_properties.title='Python Outbound Call Agent Technical Interview Preparation Guide'; doc.core_properties.subject='Code-grounded interview preparation'; doc.core_properties.author='OpenAI'
doc.save(OUT); print(OUT.resolve())
