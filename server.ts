import 'dotenv/config';
import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import cors from 'cors';
import express, { type Request, type Response } from 'express';
import rateLimit from 'express-rate-limit';
import helmet from 'helmet';
import mammoth from 'mammoth';
import multer from 'multer';
import { createServer as createViteServer } from 'vite';
import { WebSocketServer, WebSocket } from 'ws';
import type {
  AgentPersona,
  Assessment,
  BotEmote,
  BotGesture,
  BotStageMotion,
  BotState,
  ClassroomSession,
  ClassroomWsEvent,
  HealthReport,
  HealthSubsystem,
  LessonScriptMaterialContent,
  LiveLessonStep,
  ManimSceneContent,
  NotesMaterialContent,
  SlidesMaterialContent,
  StageZone,
  TimetableJob,
  UniversityRole,
  VoiceName,
  WhiteboardPrimitive,
  WorkedExampleContent,
} from './shared/types.ts';
import {
  answerDoubtDeskAgent,
  answerLiveDoubtAgent,
  generateAssessmentAgent,
  generateLiveLessonScript,
  generateOnSpotConceptSceneAgent,
  generateOnSpotSlidesAgent,
  gradeSubmissionAgent,
  ingestSyllabusAgent,
  parseAcademicCalendarAgent,
  parseDailyTimetableAgent,
  runPreClassPrepAgent,
} from './server/agents.ts';
import {
  probeManimEnvironment,
  resolveSafeRenderAsset,
  runManimMultiAgentPipeline,
} from './server/manimPipeline.ts';
import {
  assertStudentAccess,
  extractActorFromRequest,
  requireAuth,
  requireRoles,
  signJwt,
  verifyJwt,
} from './server/auth.ts';
import { buildPersonaSystemPrompt } from './server/botFactory.ts';
import {
  authenticateUniversityUser,
  completeDiagnosticAttempt,
  createAppeal,
  createDepartment,
  createDiagnosticAttempt,
  createLessonPipeline,
  createNotice,
  createPoll,
  createProgram,
  createRoom,
  createSection,
  createStructuredLectureScript,
  createSubjectPersona,
  db,
  deleteDepartment,
  deleteHoliday,
  deleteProgram,
  deleteRoom,
  deleteSection,
  deleteStudentFaceDescriptor,
  getAssessmentById,
  getDiagnosticAttemptById,
  getIstDateString,
  getLatestLessonPipelineBySession,
  getLatestStructuredLectureByModule,
  getLatestStructuredLectureBySession,
  getLatestStructuredLectureByStudent,
  getLessonPipelineById,
  getMaterialById,
  getPersonaById,
  getPersonaBySubject,
  getPollById,
  getQualitySummary,
  getSessionById,
  getStructuredLectureScriptById,
  getStudentById,
  getStudentFaceDescriptor,
  getStudentRapport,
  getSubjectById,
  getSystemPersona,
  getTimetableJobById,
  getUnitById,
  getUserById,
  getUserByRole,
  isIstHoliday,
  issueCheckinCode,
  joinOrCreateStudentByRollNo,
  listAppeals,
  listAssessments,
  listAttendance,
  listAuditLogs,
  listDepartments,
  listEngagementLogs,
  listFacultyProgress,
  listHolidays,
  listMaterialsByUnit,
  listNotices,
  listPersonas,
  listPolls,
  listPredictions,
  listPrograms,
  listQualityBenchmarkRuns,
  listRooms,
  listSections,
  listSessions,
  listStudents,
  listSubjects,
  listSubmissions,
  listTimetableJobs,
  listUsers,
  logAuditEvent,
  recordQualityRun,
  registerUniversityAccount,
  resolveAppeal,
  saveLessonPipelineSegments,
  saveQualityBenchmarkRun,
  saveStudentFaceDescriptor,
  updatePersonaState,
  upsertFacultyProgress,
  upsertHoliday,
  upsertStudentRapport,
  verifyCheckinCode,
  votePoll,
} from './server/db.ts';
import {
  formatGeminiError,
  synthesizeFacultySpeech,
  transcribeStudentAudio,
} from './server/gemini.ts';
import {
  answerPipelineInterruptWithGemini,
  buildLearnerPersona,
  evaluateQualityBenchmarkTopic,
  generateAndVerifySegmentWithGemini,
  generateDiagnosticQuestions,
  getFacultyCatalogWithDynamicSubjects,
  planLessonPipelineWithGemini,
  QUALITY_BENCHMARK_TOPICS,
  resolveGroundingContext,
  scoreDiagnosticAnswers,
  streamSegmentNarrationSentences,
} from './server/teachingPipeline.ts';
import {
  evaluateCheckAnswer,
  generateAlternativeExplanation,
  generateValidatedLectureScript,
} from './server/lessonScriptEngine.ts';
import { buildPptxBuffer } from './server/pptx.ts';
import { recomputeBehaviorPredictions } from './server/predictor.ts';
import { indexSyllabusChunks } from './server/rag.ts';
import { runSafeCodeSandbox } from './server/sandbox.ts';
import {
  detectTimetableClashes,
  executeTimetableJob,
  startAutonomousScheduler,
} from './server/scheduler.ts';
import {
  validateAppealInput,
  validateExamBlueprint,
  validateNoticeInput,
  validatePersonaPatch,
  validatePollVote,
  validateWhiteboardBatch,
} from './server/validation.ts';

const PORT = Number(process.env.PORT || 3000);
const isProduction = process.env.NODE_ENV === 'production';

const ALLOWED_VOICES: VoiceName[] = ['Kore', 'Charon', 'Fenrir', 'Puck', 'Zephyr'];
const ALLOWED_ROLES: UniversityRole[] = ['admin', 'hod', 'faculty', 'exam_cell', 'student'];

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => {
    const allowed = [
      'application/pdf',
      'text/plain',
      'text/markdown',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/octet-stream',
    ];
    if (allowed.includes(file.mimetype) || /\.(pdf|txt|md|docx)$/i.test(file.originalname)) {
      cb(null, true);
    } else {
      cb(new Error('Only PDF, DOCX, Markdown, or TXT syllabus files are supported.'));
    }
  },
});

const audioUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 8 * 1024 * 1024 },
});

function parseId(value: unknown): number | null {
  const n = Number(value);
  return Number.isInteger(n) && n > 0 ? n : null;
}

function cosineSimilarityVec(a: number[], b: number[]): number {
  if (a.length === 0 || b.length === 0 || a.length !== b.length) return 0;
  let dot = 0;
  let na = 0;
  let nb = 0;
  for (let i = 0; i < a.length; i++) {
    dot += a[i] * b[i];
    na += a[i] * a[i];
    nb += b[i] * b[i];
  }
  const denom = Math.sqrt(na) * Math.sqrt(nb);
  return denom === 0 ? 0 : dot / denom;
}

function handleError(res: Response, err: unknown, fallbackStatus = 500) {
  const formatted = formatGeminiError(err);
  const message = formatted.message || 'Unexpected server error';
  const status = message.includes('not found')
    ? 404
    : /\[503\]|UNAVAILABLE|high demand|overloaded/i.test(message)
      ? 503
      : /\[429\]|RESOURCE_EXHAUSTED|quota/i.test(message)
        ? 429
        : fallbackStatus;
  res.status(status).json({ error: message });
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);

  const allowedOrigins = (process.env.ALLOWED_ORIGINS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);

  app.use(
    helmet({
      contentSecurityPolicy: false,
      crossOriginEmbedderPolicy: false,
    })
  );
  app.use(
    cors({
      origin: (origin, cb) => {
        if (!origin || allowedOrigins.length === 0 || allowedOrigins.includes(origin)) {
          cb(null, true);
        } else {
          cb(new Error('Origin not allowed by CORS policy'));
        }
      },
      credentials: true,
    })
  );
  app.use(express.json({ limit: '5mb' }));

  const authLimiter = rateLimit({
    windowMs: 15 * 60 * 1000,
    limit: 60,
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: { error: 'Too many authentication attempts. Please try again shortly.' },
  });

  const aiLimiter = rateLimit({
    windowMs: 60 * 1000,
    limit: 40,
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: { error: 'AI generation rate limit reached. Please wait a few seconds.' },
  });

  app.use('/api/auth/login', authLimiter);
  app.use('/api/auth/register', authLimiter);
  app.use('/api/lecture', aiLimiter);
  app.use('/api/pipeline', aiLimiter);
  app.use('/api/classroom/generate-pptx', aiLimiter);
  app.use('/api/classroom/generate-video-scene', aiLimiter);
  app.use('/api/admin/exams/generate', aiLimiter);

  const server = http.createServer(app);
  const wss = new WebSocketServer({ server, path: '/ws/classroom' });

  interface WsClientMeta {
    ws: WebSocket;
    user_id: number;
    role: UniversityRole;
    student_id: number | null;
    name: string;
    session_id: number | null;
  }

  const clients = new Set<WsClientMeta>();

  function broadcast(event: ClassroomWsEvent) {
    const payload = JSON.stringify(event);
    for (const client of clients) {
      if (client.ws.readyState !== WebSocket.OPEN) continue;

      if (client.role === 'student') {
        if (event.type === 'audit_logged') continue;
        if (
          event.type === 'attendance_update' &&
          event.record.student_id !== client.student_id
        ) {
          continue;
        }
        if (event.type === 'engagement_tick' && event.log.student_id !== client.student_id) {
          continue;
        }
        if (event.type === 'liberty_nudge' && event.student_id !== client.student_id) {
          continue;
        }
        if (event.type === 'assessment_published' && !event.assessment.published) {
          continue;
        }
      }
      client.ws.send(payload);
    }
  }

  function emitBotState(persona: AgentPersona | null, state: BotState, caption?: string) {
    if (!persona) return;
    updatePersonaState(persona.id, state);
    broadcast({
      type: 'bot_state_update',
      persona_id: persona.id,
      role: persona.role,
      subject_id: persona.subject_id,
      state,
      caption,
    });
  }

  function recordAudit(
    actorRole: string,
    action: string,
    targetId: string,
    details: Record<string, unknown>
  ) {
    const entry = logAuditEvent(actorRole, action, targetId, details);
    broadcast({ type: 'audit_logged', entry });
    return entry;
  }

  // Ensure any pre-existing subjects also have a unique Bot Persona
  for (const subj of listSubjects(false)) {
    if (!subj.persona) {
      createSubjectPersona(subj.id, subj.code, subj.name, subj.voice_name);
    }
  }

  const lastRecapBySession = new Map<number, number>();

  function buildHealthReport(): HealthReport {
    let dbOk = false;
    let chunkCount = 0;
    let jobCount = 0;
    let predictionCount = 0;
    try {
      db.prepare('SELECT 1').get();
      dbOk = true;
      chunkCount = Number(
        (db.prepare('SELECT COUNT(*) as c FROM syllabus_chunks').get() as { c: number }).c
      );
      jobCount = Number(
        (db.prepare('SELECT COUNT(*) as c FROM timetable_jobs').get() as { c: number }).c
      );
      predictionCount = Number(
        (db.prepare('SELECT COUNT(*) as c FROM behavior_predictions').get() as { c: number }).c
      );
    } catch {
      dbOk = false;
    }

    const hasGeminiKey = Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY.trim());
    const istDate = getIstDateString();
    const todayHoliday = isIstHoliday(istDate);
    const quality = getQualitySummary();

    const subsystems: HealthSubsystem[] = [
      {
        name: 'SQLite Database',
        status: dbOk ? 'ok' : 'degraded',
        detail: dbOk ? 'WAL mode · university hierarchy & audit schema active' : 'Connection check failed',
      },
      {
        name: 'Vector RAG Store',
        status: dbOk ? 'ok' : 'degraded',
        detail: `${chunkCount} indexed syllabus chunks · citation verifier active`,
      },
      {
        name: 'Gemini API Brain',
        status: hasGeminiKey ? 'ok' : 'missing',
        detail: hasGeminiKey
          ? 'gemini-4-hydrogen + gemini-embedding-2 · zero-PII prompt sanitizer active'
          : 'GEMINI_API_KEY not configured (Demo Mode still runs offline)',
      },
      {
        name: 'TTS & STT Voice Engine',
        status: hasGeminiKey ? 'ok' : 'missing',
        detail: hasGeminiKey
          ? 'gemini-3.8-flash-lite-tts + gemini-3.5-transcribe + Web Audio lip-sync'
          : 'Requires GEMINI_API_KEY',
      },
      {
        name: 'PPTX Slide Compiler',
        status: 'ok',
        detail: 'pptxgenjs editable export ready',
      },
      {
        name: 'Local Code Sandbox',
        status: 'ok',
        detail: 'Isolated worker_threads VM (48MB cap, 850ms timeout)',
      },
      {
        name: 'Autonomous IST Scheduler',
        status: 'ok',
        detail: `Asia/Kolkata (${istDate}${todayHoliday ? ` · Holiday: ${todayHoliday.name}` : ''}) · ${jobCount} jobs`,
      },
      {
        name: 'WebSocket Classroom Hub',
        status: 'ok',
        detail: `${clients.size} connected client${clients.size === 1 ? '' : 's'} · stage motion + polls`,
      },
      {
        name: 'Biometric Privacy & Opt-Out',
        status: 'ok',
        detail: 'AES-256-GCM at rest · consent + non-camera opt-out + right-to-delete',
      },
      {
        name: 'Ethical MentorBot Predictor',
        status: 'ok',
        detail: `${predictionCount} academic forecasts (decoupled from webcam attention)`,
      },
    ];

    return {
      ok: dbOk && (hasGeminiKey || quality.demo_mode_active),
      clients: clients.size,
      timezone: 'Asia/Kolkata',
      checked_at: new Date().toISOString(),
      subsystems,
      quality,
    };
  }

  wss.on('connection', (ws, req) => {
    const reqUrl = new URL(req.url || '/ws/classroom', 'http://localhost');
    const token = reqUrl.searchParams.get('token');
    const claims = verifyJwt(token);
    if (!claims) {
      ws.close(4401, 'Authentication required');
      return;
    }

    const meta: WsClientMeta = {
      ws,
      user_id: claims.user_id,
      role: claims.role,
      student_id: claims.student_id ?? null,
      name: claims.name,
      session_id: reqUrl.searchParams.get('session_id')
        ? parseId(reqUrl.searchParams.get('session_id'))
        : null,
    };
    clients.add(meta);
    const clientId = crypto.randomUUID().slice(0, 8);
    ws.send(
      JSON.stringify({
        type: 'connected',
        client_id: clientId,
        online_count: clients.size,
      } satisfies ClassroomWsEvent)
    );

    ws.on('message', (raw) => {
      try {
        const msg = JSON.parse(String(raw)) as {
          type?: string;
          session_id?: number;
          elements?: WhiteboardPrimitive[];
        };
        if (msg.type === 'subscribe' && msg.session_id) {
          meta.session_id = parseId(msg.session_id);
          return;
        }
        if (msg.type === 'whiteboard_annotate' && msg.session_id && Array.isArray(msg.elements)) {
          const session = getSessionById(msg.session_id);
          if (!session) return;
          if (meta.role === 'student') {
            const unit = getUnitById(session.unit_id);
            if (!unit || unit.prep_status !== 'published') return;
          }
          const sanitized = validateWhiteboardBatch(
            msg.elements,
            meta.role === 'student' ? 'student' : 'agent'
          );
          const existingIds = new Set(session.whiteboard.map((el) => el.id));
          const novel = sanitized.filter((el) => el.id && !existingIds.has(el.id));
          if (novel.length === 0) return;
          const merged = [...session.whiteboard, ...novel].slice(-200);
          db.prepare('UPDATE sessions SET whiteboard_json = ? WHERE id = ?').run(
            JSON.stringify(merged),
            session.id
          );
          broadcast({
            type: 'whiteboard_draw',
            session_id: session.id,
            elements: novel,
          });
        }
      } catch {
        // Ignore malformed websocket frames
      }
    });

    ws.on('close', () => {
      clients.delete(meta);
    });
  });

  // ---------------------------------------------------------------------------
  // AUTH & UNIVERSITY RBAC (Verified Credentials + Fail-Closed JWT HS256)
  // ---------------------------------------------------------------------------
  app.get('/api/auth/demo-accounts', (_req, res) => {
    if (isProduction && process.env.ALLOW_DEMO_HINTS !== 'true') {
      res.status(404).json({ error: 'Not available in production.' });
      return;
    }
    res.json({
      default_password: process.env.SCHOLA_DEFAULT_USER_PASSWORD || 'schola2026',
      accounts: [
        { role: 'student', label: 'Student (Aarav Sharma)', email: 'aarav.sharma@schola.edu' },
        { role: 'student', label: 'Student (Meera Nair)', email: 'meera.nair@schola.edu' },
        { role: 'faculty', label: 'Faculty (Dr. Arjun Verma)', email: 'faculty.cse@schola.edu' },
        { role: 'hod', label: 'HOD (Prof. Kavita Deshpande)', email: 'hod.cse@schola.edu' },
        { role: 'admin', label: 'Admin (Dr. Rajesh Kulkarni)', email: 'admin@schola.edu' },
        { role: 'exam_cell', label: 'Exam Cell (Ms. Sunita Rao)', email: 'examcell@schola.edu' },
      ],
    });
  });

  app.get('/api/auth/users', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    res.json({ users: listUsers() });
  });

  app.post('/api/auth/student-join', (req, res) => {
    try {
      const rollNo = String(req.body?.roll_no ?? '').trim();
      const name = String(req.body?.name ?? '').trim();
      if (!rollNo || rollNo.length < 3) {
        res.status(400).json({ error: 'Please enter your university roll number (e.g. 2026CS01).' });
        return;
      }
      const joined = joinOrCreateStudentByRollNo(rollNo, name || undefined);
      const token = signJwt({
        user_id: joined.user.id,
        email: joined.user.email,
        name: joined.user.name,
        role: 'student',
        student_id: joined.student.id,
        department_id: joined.user.department_id,
      });
      recordAudit('student', 'auth:student_roll_join', String(joined.student.id), {
        roll_no: joined.student.roll_no,
      });
      res.json({ token, user: joined.user, student_id: joined.student.id, student: joined.student });
    } catch (err) {
      handleError(res, err, 400);
    }
  });

  // Smart Board Kiosk Feed (for classroom smart boards — no student password required)
  app.get('/api/smartboard/room/:roomCode', (req, res) => {
    try {
      const roomCode = String(req.params.roomCode || 'LH-101').trim().toUpperCase();
      const rooms = listRooms();
      const room = rooms.find((r) => r.code.toUpperCase() === roomCode) ?? {
        id: 0,
        code: roomCode,
        building: 'Academic Block',
        capacity: 60,
      };
      const allJobs = listTimetableJobs().filter(
        (j) => (j.room_code || 'LH-101').toUpperCase() === roomCode && j.enabled
      );
      const allSessions = listSessions().filter(
        (s) => (s.room_code || 'LH-101').toUpperCase() === roomCode
      );
      const publishedSubjects = listSubjects(true).map((s) => ({
        ...s,
        units: (s.units ?? []).filter((u) => u.prep_status === 'published'),
      })).filter((s) => s.units.length > 0);

      const publishedUnitIds = new Set<number>();
      for (const s of publishedSubjects) {
        for (const u of s.units ?? []) publishedUnitIds.add(u.id);
      }
      const roomSessions = allSessions.filter((s) => publishedUnitIds.has(s.unit_id));
      const activeSession =
        roomSessions.find((s) => s.status === 'live') ?? roomSessions[0] ?? null;
      const activeLecture = activeSession
        ? getLatestStructuredLectureBySession(activeSession.id)
        : null;

      const nowMs = Date.now();
      const dueJob =
        allJobs.find((j) => {
          if (j.job_type !== 'live_class' || j.status !== 'scheduled') return false;
          const sched = Date.parse(j.scheduled_at);
          const grace = Math.max(1, j.misfire_grace_minutes || 15) * 60 * 1000;
          return !Number.isNaN(sched) && nowMs >= sched && nowMs - sched <= grace;
        }) ?? null;

      const kioskSchedule = allJobs.filter((j) => j.status !== 'failed');

      res.json({
        room,
        rooms,
        ist_date: getIstDateString(),
        server_time_iso: new Date().toISOString(),
        schedule: kioskSchedule,
        sessions: roomSessions,
        active_session: activeSession,
        active_lecture: activeLecture,
        due_job: dueJob,
        published_subjects: publishedSubjects,
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/smartboard/room/:roomCode/auto-start', async (req, res) => {
    try {
      const roomCode = String(req.params.roomCode || 'LH-101').trim().toUpperCase();
      const requestedSessionId = req.body?.session_id ? parseId(req.body.session_id) : null;
      const requestedJobId = req.body?.job_id ? parseId(req.body.job_id) : null;

      if (requestedJobId) {
        const job = getTimetableJobById(requestedJobId);
        if (!job) {
          res.status(404).json({ error: 'Timetable slot not found.' });
          return;
        }
        await executeTimetableJob(
          job.id,
          { broadcast, startLiveSession: async (sid, tts) => { await startLiveSessionInternal(sid, tts); } },
          { manualTrigger: true }
        );
      }

      const sessions = listSessions().filter(
        (s) => (s.room_code || 'LH-101').toUpperCase() === roomCode
      );
      let targetSession = requestedSessionId
        ? sessions.find((s) => s.id === requestedSessionId) ?? getSessionById(requestedSessionId)
        : sessions.find((s) => s.status === 'live') ?? sessions[0] ?? null;

      if (!targetSession) {
        res.status(404).json({ error: `No published class session scheduled for room ${roomCode}.` });
        return;
      }

      const unit = getUnitById(targetSession.unit_id);
      if (!unit || unit.prep_status !== 'published') {
        res.status(403).json({ error: 'Scheduled unit awaits HOD approval before Smart Board launch.' });
        return;
      }

      if (targetSession.status !== 'live') {
        db.prepare("UPDATE sessions SET status = 'live' WHERE id = ?").run(targetSession.id);
        targetSession = getSessionById(targetSession.id)!;
        broadcast({ type: 'session_updated', session: targetSession });
      }

      let lecture = getLatestStructuredLectureBySession(targetSession.id);
      if (!lecture) {
        const grounding = await resolveGroundingContext({
          topic: unit.title,
          subjectId: targetSession.subject_id,
          unitId: unit.id,
          moduleId: null,
        });
        const subject = getSubjectById(targetSession.subject_id);
        const persona = buildLearnerPersona({
          learnerMode: 'student',
          facultyTrack: null,
          depthLevel: 'beginner',
          subject,
        });
        const generated = await generateValidatedLectureScript({
          topic: unit.title,
          learnerMode: 'student',
          facultyTrack: null,
          depthLevel: 'beginner',
          personaName: persona.personaName,
          personaPrompt: persona.personaPrompt,
          groundingText: grounding.groundingText,
        });
        lecture = createStructuredLectureScript({
          session_id: targetSession.id,
          subject_id: targetSession.subject_id,
          unit_id: unit.id,
          topic: unit.title,
          learner_mode: 'student',
          depth_level: 'beginner',
          persona_name: persona.personaName,
          validation_attempts: generated.validationAttempts,
          schema_valid: generated.schemaValid,
          steps: generated.steps,
          grounding_sources: grounding.groundingSources,
        });
      }

      recordAudit('smartboard', 'smartboard:auto_started', String(targetSession.id), {
        room_code: roomCode,
        lecture_id: lecture.id,
      });

      const kioskToken = signJwt(
        {
          user_id: 0,
          email: `smartboard-${roomCode.toLowerCase()}@schola.local`,
          name: `Smart Board ${roomCode}`,
          role: 'student',
          student_id: null,
          department_id: null,
        },
        60 * 60 * 6
      );

      res.json({ session: targetSession, lecture, kiosk_token: kioskToken });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/auth/login', (req, res) => {
    const email = String(req.body?.email ?? '').trim().toLowerCase();
    const password = String(req.body?.password ?? '');
    if (!email || !password) {
      res.status(400).json({ error: 'University email and password are required.' });
      return;
    }
    const authenticatedUser = authenticateUniversityUser(email, password);
    if (!authenticatedUser) {
      recordAudit('anonymous', 'auth:login_failed', email, { reason: 'invalid_credentials' });
      res.status(401).json({ error: 'Invalid email or password.' });
      return;
    }

    const token = signJwt({
      user_id: authenticatedUser.id,
      email: authenticatedUser.email,
      name: authenticatedUser.name,
      role: authenticatedUser.role,
      student_id: authenticatedUser.student_id,
      department_id: authenticatedUser.department_id,
    });
    recordAudit(authenticatedUser.role, 'auth:login', String(authenticatedUser.id), {
      email: authenticatedUser.email,
      student_id: authenticatedUser.student_id,
    });
    res.json({
      token,
      user: authenticatedUser,
      student_id: authenticatedUser.student_id,
    });
  });

  app.post('/api/auth/register', (req, res) => {
    try {
      const email = String(req.body?.email ?? '').trim().toLowerCase();
      const name = String(req.body?.name ?? '').trim();
      const password = String(req.body?.password ?? '');
      const requestedRole = String(req.body?.role ?? 'student').trim() as UniversityRole;
      const rollNo = req.body?.roll_no ? String(req.body.roll_no).trim() : null;
      const departmentId = req.body?.department_id ? parseId(req.body.department_id) : null;

      if (!email || !email.includes('@') || name.length < 2 || password.length < 6) {
        res.status(400).json({
          error: 'Valid email, full name, and password (minimum 6 characters) are required.',
        });
        return;
      }

      // Self-registration only permits student accounts; staff roles require admin auth
      let finalRole: UniversityRole = 'student';
      if (requestedRole !== 'student') {
        const adminActor = requireRoles(req, res, ['admin', 'hod']);
        if (!adminActor) return;
        if (!ALLOWED_ROLES.includes(requestedRole)) {
          res.status(400).json({ error: 'Invalid university role.' });
          return;
        }
        finalRole = requestedRole;
      }

      const created = registerUniversityAccount({
        email,
        name,
        password,
        role: finalRole,
        department_id: departmentId,
        roll_no: rollNo,
      });

      const token = signJwt({
        user_id: created.id,
        email: created.email,
        name: created.name,
        role: created.role,
        student_id: created.student_id,
        department_id: created.department_id,
      });
      recordAudit(created.role, 'auth:registered', String(created.id), {
        email: created.email,
        student_id: created.student_id,
      });
      res.status(201).json({ token, user: created, student_id: created.student_id });
    } catch (err) {
      handleError(res, err, 409);
    }
  });

  app.post('/api/auth/switch-role', (req, res) => {
    const actor = requireRoles(req, res, ['admin']);
    if (!actor) return;
    const rawRole = String(req.body?.role ?? '').trim() as UniversityRole;
    if (!ALLOWED_ROLES.includes(rawRole)) {
      res.status(400).json({ error: 'Invalid university role requested.' });
      return;
    }
    const user = getUserByRole(rawRole);
    if (!user) {
      res.status(404).json({ error: 'No university account configured for this role.' });
      return;
    }
    const token = signJwt({
      user_id: user.id,
      email: user.email,
      name: user.name,
      role: user.role,
      student_id: null,
      department_id: user.department_id,
    });
    recordAudit(actor.role, 'auth:admin_impersonate_role', String(user.id), {
      switched_to: user.role,
      by: actor.email,
    });
    res.json({ token, user });
  });

  app.get('/api/auth/me', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const user = getUserById(actor.user_id) ?? getUserByRole(actor.role);
    res.json({ actor, user });
  });

  // ---------------------------------------------------------------------------
  // SHARED BOOTSTRAP & HEALTH DIAGNOSTICS (Fail-Closed + Role-Scoped)
  // ---------------------------------------------------------------------------
  app.get('/api/health', (_req, res) => {
    res.json(buildHealthReport());
  });

  app.get('/api/manim/capabilities', async (_req, res) => {
    try {
      const { status } = await probeManimEnvironment();
      res.json(status);
    } catch (err) {
      handleError(res, err);
    }
  });

  app.get('/api/manim/helpers.py', (_req, res) => {
    const helperPath = path.resolve(process.cwd(), 'server', 'manim', 'schola_helpers.py');
    if (!fs.existsSync(helperPath)) {
      res.status(404).json({ error: 'Helper module not found.' });
      return;
    }
    res.setHeader('Content-Type', 'text/x-python; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="schola_helpers.py"');
    res.sendFile(helperPath);
  });

  app.get('/api/manim/video/:bundleId/:filename', (req, res) => {
    const safePath = resolveSafeRenderAsset(String(req.params.bundleId ?? ''), String(req.params.filename ?? ''));
    if (!safePath) {
      res.status(404).json({ error: 'Rendered asset not found.' });
      return;
    }
    if (safePath.endsWith('.py')) {
      res.setHeader('Content-Type', 'text/x-python; charset=utf-8');
    } else if (safePath.endsWith('.mp4')) {
      res.setHeader('Content-Type', 'video/mp4');
    }
    res.sendFile(safePath);
  });

  app.get('/api/bootstrap', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;

    try {
      const isStudent = actor.role === 'student';

      const rawSubjects = listSubjects(isStudent);
      const subjects = isStudent
        ? rawSubjects
            .map((s) => ({
              ...s,
              units: (s.units ?? []).filter((u) => u.prep_status === 'published'),
            }))
            .filter((s) => s.units.length > 0)
        : rawSubjects;

      const publishedUnitIds = new Set<number>();
      if (isStudent) {
        for (const s of subjects) {
          for (const u of s.units ?? []) {
            publishedUnitIds.add(u.id);
          }
        }
      }

      const rawSessions = listSessions();
      const sessions = isStudent
        ? rawSessions.filter((sess) => publishedUnitIds.has(sess.unit_id))
        : rawSessions;

      const assessments = listAssessments(isStudent);
      const ownStudentId = actor.student_id;

      const allStudents = listStudents();
      const scopedStudents = isStudent
        ? allStudents.filter((s) => s.id === ownStudentId)
        : allStudents;

      const allSubmissions = listSubmissions();
      const scopedSubmissions = isStudent
        ? allSubmissions.filter((s) => s.student_id === ownStudentId)
        : allSubmissions;

      const allAttendance = listAttendance();
      const scopedAttendance = isStudent
        ? allAttendance.filter((a) => a.student_id === ownStudentId)
        : allAttendance;

      const allEngagement = listEngagementLogs();
      const scopedEngagement = isStudent
        ? allEngagement.filter((e) => e.student_id === ownStudentId)
        : allEngagement;

      const allPredictions = listPredictions();
      const scopedPredictions = isStudent
        ? allPredictions.filter((p) => p.student_id === ownStudentId)
        : allPredictions;

      const allAppeals = listAppeals();
      const scopedAppeals = isStudent
        ? allAppeals.filter((a) => a.student_id === ownStudentId)
        : allAppeals;

      res.json({
        subjects,
        sessions,
        students: scopedStudents,
        assessments,
        submissions: scopedSubmissions,
        attendance: scopedAttendance,
        engagement: scopedEngagement,
        predictions: scopedPredictions,
        personas: listPersonas(),
        jobs: isStudent ? [] : listTimetableJobs(),
        audit_logs: isStudent ? [] : listAuditLogs(50),
        users: isStudent ? [] : listUsers(),
        departments: listDepartments(),
        programs: listPrograms(),
        sections: listSections(),
        rooms: listRooms(),
        holidays: listHolidays(),
        notices: listNotices(20),
        appeals: scopedAppeals,
        polls: listPolls(),
        health: buildHealthReport(),
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // VERTICAL-SLICE OFFLINE-RESILIENT DEMO MODE (--demo-mode)
  // ---------------------------------------------------------------------------
  app.post('/api/admin/demo-mode', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    try {
      const existing = db
        .prepare("SELECT id FROM subjects WHERE code = 'CS301' LIMIT 1")
        .get() as { id: number } | undefined;

      if (existing) {
        const subject = getSubjectById(existing.id);
        const existingSession = listSessions().find((s) => s.subject_id === existing.id) ?? null;
        res.json({
          demo_ready: true,
          already_loaded: true,
          subject,
          session: existingSession,
          message: 'Vertical-slice Demo Mode (CS301) is already active.',
        });
        return;
      }

      const cseDept = db.prepare("SELECT id FROM departments WHERE code = 'CSE'").get() as
        | { id: number }
        | undefined;
      const syllabusText = [
        'CS301 — Algorithms & Problem Solving (Semester 4, 4 Credits)',
        'Unit 1: Divide & Conquer and Recurrence Relations',
        'Topics: Recurrence Tree Method, Master Theorem Cases, Merge Sort Analysis, Binary Search Invariants, Quicksort Partitioning',
        'Learning Outcomes: CO1 Formulate divide-and-conquer recurrences; CO2 Apply Master Theorem to bound asymptotic runtime; CO3 Verify algorithm correctness via loop invariants.',
      ].join('\n');

      const subjInfo = db
        .prepare(
          `INSERT INTO subjects (code, name, semester, credits, voice_name, department_id, syllabus_filename, syllabus_text)
           VALUES ('CS301', 'Algorithms & Problem Solving', 'Semester 4', 4, 'Kore', ?, 'CS301_Algorithms_Demo.md', ?)`
        )
        .run(cseDept?.id ?? null, syllabusText);
      const subjectId = Number(subjInfo.lastInsertRowid);

      const unitInfo = db
        .prepare(
          `INSERT INTO units (
            subject_id, unit_number, title, topics_json, learning_outcomes_json,
            prep_status, faculty_reviewed_by, hod_approved_by, auto_publish
          ) VALUES (?, 1, 'Divide & Conquer and Recurrence Relations', ?, ?, 'published', ?, ?, 0)`
        )
        .run(
          subjectId,
          JSON.stringify([
            'Recurrence Tree Method',
            'Master Theorem Cases',
            'Merge Sort Analysis',
            'Binary Search Invariants',
          ]),
          JSON.stringify([
            'CO1: Formulate divide-and-conquer recurrences for recursive algorithms',
            'CO2: Apply the Master Theorem to prove O(n log n) complexity',
            'CO3: Verify recursive correctness using invariants and base cases',
          ]),
          'Dr. Arjun Verma (Faculty Reviewer)',
          'Prof. Kavita Deshpande (Dean/HOD)'
        );
      const unitId = Number(unitInfo.lastInsertRowid);

      // Insert deterministic local RAG chunks (offline-resilient)
      const insChunk = db.prepare(
        'INSERT INTO syllabus_chunks (subject_id, unit_number, chunk_text, embedding_json) VALUES (?, 1, ?, ?)'
      );
      insChunk.run(
        subjectId,
        'Unit 1 Divide & Conquer: Splits a problem of size n into a subproblems of size n/b, solves recursively, and combines in f(n) work: T(n) = aT(n/b) + f(n).',
        '[]'
      );
      insChunk.run(
        subjectId,
        'Unit 1 Merge Sort Analysis: Splits array into 2 halves (a=2, b=2) with linear merge f(n) = Theta(n). By Master Theorem Case 2, T(n) = Theta(n log n).',
        '[]'
      );
      insChunk.run(
        subjectId,
        'Unit 1 Binary Search Invariants: Halves sorted search interval each step (a=1, b=2, f(n)=O(1)), yielding T(n) = Theta(log n) worst-case runtime.',
        '[]'
      );

      const persona = createSubjectPersona(
        subjectId,
        'CS301',
        'Algorithms & Problem Solving',
        'Kore'
      );
      broadcast({ type: 'persona_updated', persona });

      const slidesContent: SlidesMaterialContent = {
        topic_title: 'Divide & Conquer and Recurrence Relations',
        editable_pptx: true,
        marp_markdown: `---\nmarp: true\n---\n# CS301 · Unit 1: Divide & Conquer\n- Break problem into independent subproblems\n- Solve subproblems recursively\n- Combine partial solutions in f(n) time`,
        slides: [
          {
            title: 'Divide & Conquer Blueprint',
            subtitle: 'CS301 · Unit 1 Foundation',
            bullets: [
              'Divide problem of size n into a subproblems of size n/b',
              'Conquer subproblems recursively down to base case',
              'Combine partial outputs in f(n) work',
            ],
            formula: 'T(n) = aT(n/b) + f(n)',
            speaker_notes: 'Welcome everyone! Let us anchor the three phases of divide and conquer.',
            syllabus_citation: 'Unit 1 · Divide & Conquer Paradigm',
          },
          {
            title: 'Merge Sort Recurrence Tree',
            subtitle: 'Visualizing log2(n) levels of linear work',
            bullets: [
              'Each level splits into 2 halves (a=2, b=2)',
              'Total merge work at every level equals c·n',
              'Tree height is log2(n), yielding Theta(n log n)',
            ],
            formula: 'T(n) = 2T(n/2) + Theta(n) => Theta(n log n)',
            speaker_notes: 'Walk to the center board and point directly at the tree levels.',
            syllabus_citation: 'Unit 1 · Merge Sort Analysis',
          },
          {
            title: 'Master Theorem Decision Cases',
            subtitle: 'Comparing f(n) against n^(log_b a)',
            bullets: [
              'Case 1 (Leaves dominate): f(n) = O(n^(log_b a - eps))',
              'Case 2 (Balanced levels): f(n) = Theta(n^(log_b a))',
              'Case 3 (Root dominates): f(n) = Omega(n^(log_b a + eps))',
            ],
            formula: 'c_crit = log_b(a)',
            speaker_notes: 'Compare leaf cost versus combine cost before picking the case.',
            syllabus_citation: 'Unit 1 · Master Theorem Cases',
          },
          {
            title: 'Binary Search Loop Invariant',
            subtitle: 'Proving logarithmic convergence',
            bullets: [
              'Invariant: target, if present, lies strictly inside [lo, hi]',
              'Each step discards half the interval: T(n) = T(n/2) + O(1)',
              'Guaranteed termination in floor(log2 n) + 1 checks',
            ],
            formula: 'T(n) = T(n/2) + O(1) => Theta(log n)',
            speaker_notes: 'Check the midpoint update carefully to avoid integer overflow.',
            syllabus_citation: 'Unit 1 · Binary Search Invariants',
          },
        ],
      };

      const notesContent: NotesMaterialContent = {
        topic_title: 'Divide & Conquer and Recurrence Relations',
        summary:
          'Divide-and-conquer algorithms partition inputs into smaller self-similar subproblems, solve recursively, and combine results. Recurrence trees and the Master Theorem establish tight asymptotic bounds.',
        syllabus_citation: 'Unit 1 · Divide & Conquer and Recurrence Relations',
        key_concepts: [
          {
            term: 'Recurrence Relation',
            explanation: 'An equation defining T(n) in terms of runtime on smaller inputs, such as T(n) = 2T(n/2) + n.',
          },
          {
            term: 'Master Theorem',
            explanation: 'Closed-form asymptotic method comparing combine work f(n) with critical exponent n^(log_b a).',
          },
          {
            term: 'Loop Invariant',
            explanation: 'Logical predicate preserved across every recursive or iterative narrowing step.',
          },
        ],
        formulas_or_rules: [
          'T(n) = aT(n/b) + f(n)',
          'Merge Sort: T(n) = 2T(n/2) + Theta(n) = Theta(n log n)',
          'Binary Search: T(n) = T(n/2) + Theta(1) = Theta(log n)',
        ],
        sections: [
          {
            heading: '1. Three-Step Structure',
            body: 'Divide breaks the input cleanly; Conquer recurses until base size; Combine merges answers without redundant scanning.',
          },
          {
            heading: '2. Why Balanced Trees Matter',
            body: 'When every recursion level performs equal work c·n across log2(n) levels, total cost scales cleanly as n log n instead of n^2.',
          },
        ],
        markdown:
          '# Unit 1 Notes — Divide & Conquer\n\n- **Master Form:** `T(n) = aT(n/b) + f(n)`\n- **Merge Sort:** `Theta(n log n)`\n- **Binary Search:** `Theta(log n)`',
      };

      const manimContent: ManimSceneContent = {
        scene_name: 'MergeSortRecurrenceTree',
        title: 'Merge Sort Recurrence Tree — Level-by-Level Work',
        duration_sec: 12,
        pause_timestamps: [
          {
            sec: 4,
            label: 'Level 1 Split',
            explanation: 'Notice how two halves of size n/2 still sum to n total elements.',
          },
          {
            sec: 8,
            label: 'Total Cost Sum',
            explanation: 'Summing n work across log2(n) balanced levels proves Theta(n log n).',
          },
        ],
        python_manim_code:
          'from manim import *\nclass MergeSortRecurrenceTree(Scene):\n    def construct(self):\n        root = RoundedRectangle(width=2.8, height=0.8).set_color(BLUE)\n        self.play(Create(root))',
        elements: [
          { id: 'm1', kind: 'rect', x: 300, y: 40, w: 200, h: 52, label: 'T(n)  [work = n]', color: '#2563EB', enter_sec: 0.5 },
          { id: 'm2', kind: 'arrow', x: 360, y: 92, x2: 210, y2: 165, color: '#475569', enter_sec: 2.0 },
          { id: 'm3', kind: 'arrow', x: 440, y: 92, x2: 590, y2: 165, color: '#475569', enter_sec: 2.0 },
          { id: 'm4', kind: 'rect', x: 110, y: 170, w: 190, h: 50, label: 'T(n/2) [n/2]', color: '#059669', enter_sec: 3.0 },
          { id: 'm5', kind: 'rect', x: 500, y: 170, w: 190, h: 50, label: 'T(n/2) [n/2]', color: '#059669', enter_sec: 3.2 },
          { id: 'm6', kind: 'text', x: 240, y: 310, label: 'log2(n) levels × n work = Theta(n log n)', color: '#D97706', enter_sec: 7.0 },
        ],
      };

      const sampleCode = `function mergeSortCount(arr) {
  let merges = 0;
  function sort(a) {
    if (a.length <= 1) return a;
    const mid = Math.floor(a.length / 2);
    const L = sort(a.slice(0, mid));
    const R = sort(a.slice(mid));
    const out = [];
    let i = 0, j = 0;
    while (i < L.length && j < R.length) {
      merges++;
      out.push(L[i] <= R[j] ? L[i++] : R[j++]);
    }
    return out.concat(L.slice(i), R.slice(j));
  }
  const sorted = sort(arr);
  return { sorted, merges };
}
const res = mergeSortCount([38, 27, 43, 3, 9, 82, 10]);
console.log("Sorted:", JSON.stringify(res.sorted));
console.log("Merge comparisons:", res.merges);`;

      const sandboxOut = await runSafeCodeSandbox(sampleCode);
      const exampleContent: WorkedExampleContent = {
        topic_title: 'Merge Sort Comparison Counter',
        problem_statement:
          'Verify how many merge comparisons occur when sorting 7 elements using Divide & Conquer.',
        steps: [
          { step_number: 1, title: 'Divide', explanation: 'Split the array recursively at mid = floor(n/2).' },
          { step_number: 2, title: 'Merge', explanation: 'Compare front pointers of left and right sorted halves.' },
          { step_number: 3, title: 'Observe Bound', explanation: 'Total comparisons stay strictly below n * ceil(log2 n).' },
        ],
        language: 'javascript',
        code_snippet: sampleCode,
        expected_output: 'Sorted: [3,9,10,27,38,43,82]\nMerge comparisons: 13',
        verified_output: sandboxOut.error ? sandboxOut.error : sandboxOut.stdout,
      };

      const lessonSteps: LiveLessonStep[] = [
        {
          step_index: 0,
          title: 'Greeting & Unit Objective',
          pedagogical_stage: 'greet',
          syllabus_citation: 'Unit 1 · Divide & Conquer Paradigm',
          tool_calls: [
            { tool: 'walk_to', zone: 'podium' },
            { tool: 'emote', emote: 'smile' },
            { tool: 'gesture', gesture: 'wave' },
            { tool: 'slide_change', slide_index: 0 },
            {
              tool: 'speak_segment',
              text: 'Welcome to CS301! Today we trace Divide and Conquer recurrences step by step so you can prove Theta(n log n) bounds with total clarity.',
            },
            {
              tool: 'draw_on_whiteboard',
              elements: [
                {
                  id: 'demo-root',
                  kind: 'rect',
                  x: 80,
                  y: 44,
                  w: 280,
                  h: 64,
                  text: 'T(n) = a·T(n/b) + f(n)',
                  stroke: '#1D4ED8',
                  fill: '#EFF6FF',
                  author: 'agent',
                },
              ],
            },
            { tool: 'point_at', element_id: 'demo-root' },
          ],
        },
        {
          step_index: 1,
          title: 'Recurrence Tree Walkthrough',
          pedagogical_stage: 'explain',
          syllabus_citation: 'Unit 1 · Merge Sort Analysis',
          tool_calls: [
            { tool: 'walk_to', zone: 'board_left' },
            { tool: 'emote', emote: 'thoughtful' },
            { tool: 'gesture', gesture: 'point' },
            { tool: 'slide_change', slide_index: 1 },
            {
              tool: 'speak_segment',
              text: 'Look at the board: Merge Sort splits work into two halves of size n over 2, while merging still costs linear work n at every level.',
            },
            {
              tool: 'draw_on_whiteboard',
              elements: [
                {
                  id: 'demo-arr-l',
                  kind: 'arrow',
                  x: 180,
                  y: 108,
                  x2: 140,
                  y2: 175,
                  stroke: '#475569',
                  author: 'agent',
                },
                {
                  id: 'demo-arr-r',
                  kind: 'arrow',
                  x: 260,
                  y: 108,
                  x2: 320,
                  y2: 175,
                  stroke: '#475569',
                  author: 'agent',
                },
                {
                  id: 'demo-left',
                  kind: 'rect',
                  x: 60,
                  y: 180,
                  w: 160,
                  h: 54,
                  text: 'T(n/2) · Left',
                  stroke: '#059669',
                  fill: '#ECFDF5',
                  author: 'agent',
                },
                {
                  id: 'demo-right',
                  kind: 'rect',
                  x: 250,
                  y: 180,
                  w: 160,
                  h: 54,
                  text: 'T(n/2) · Right',
                  stroke: '#059669',
                  fill: '#ECFDF5',
                  author: 'agent',
                },
              ],
            },
            { tool: 'point_at', element_id: 'demo-left' },
          ],
        },
        {
          step_index: 2,
          title: 'Master Theorem Visual Cue',
          pedagogical_stage: 'example',
          syllabus_citation: 'Unit 1 · Master Theorem Cases',
          tool_calls: [
            { tool: 'walk_to', zone: 'board_center' },
            { tool: 'emote', emote: 'excited' },
            { tool: 'gesture', gesture: 'point' },
            { tool: 'slide_change', slide_index: 2 },
            {
              tool: 'speak_segment',
              text: 'Because a equals 2 and b equals 2, the critical exponent is n to the power 1, matching our linear merge cost f of n — that lands squarely in Master Theorem Case 2.',
            },
            {
              tool: 'draw_on_whiteboard',
              elements: [
                {
                  id: 'demo-case2',
                  kind: 'highlight',
                  x: 455,
                  y: 62,
                  w: 280,
                  h: 72,
                  text: 'Case 2: f(n) = Theta(n^1) => Theta(n log n)',
                  stroke: '#D97706',
                  fill: '#FEF3C7',
                  author: 'agent',
                },
              ],
            },
            { tool: 'point_at', element_id: 'demo-case2' },
            {
              tool: 'play_prepared_clip',
              pause_sec: 4,
              note: 'Pause at Level 1 split: verify both subtrees sum to work n.',
            },
          ],
        },
        {
          step_index: 3,
          title: 'Think-Pause Check Question',
          pedagogical_stage: 'check_question',
          syllabus_citation: 'Unit 1 · Binary Search Invariants',
          wait_time_sec: 5,
          tool_calls: [
            { tool: 'walk_to', zone: 'center_stage' },
            { tool: 'emote', emote: 'encouraging' },
            { tool: 'gesture', gesture: 'raise_hand' },
            { tool: 'slide_change', slide_index: 3 },
            {
              tool: 'speak_segment',
              text: 'Pause for five seconds and test your intuition: if Binary Search only recurses into ONE half with constant work, which Master Theorem case applies?',
            },
          ],
        },
        {
          step_index: 4,
          title: 'Live Sandbox & Class Poll',
          pedagogical_stage: 'poll',
          syllabus_citation: 'Unit 1 · Merge Sort Analysis',
          tool_calls: [
            { tool: 'walk_to', zone: 'board_right' },
            { tool: 'emote', emote: 'encouraging' },
            { tool: 'gesture', gesture: 'nod' },
            {
              tool: 'speak_segment',
              text: 'Let us execute the verified Merge Sort counter live in our sandbox and take a quick class pulse poll before moving to the summary.',
            },
            {
              tool: 'run_live_example',
              code_snippet: sampleCode,
              explanation: 'Pre-verified Merge Sort comparison count on 7 elements.',
            },
            {
              tool: 'run_poll',
              question: 'Which complexity bound matches T(n) = T(n/2) + O(1) for Binary Search?',
              options: ['Theta(log n) — Ready to continue', 'Theta(n) — Need a quick check', 'Walk through Master Theorem again'],
            },
          ],
        },
        {
          step_index: 5,
          title: 'Summary & Homework Preview',
          pedagogical_stage: 'summarize',
          syllabus_citation: 'Unit 1 · Divide & Conquer and Recurrence Relations',
          tool_calls: [
            { tool: 'walk_to', zone: 'podium' },
            { tool: 'emote', emote: 'smile' },
            { tool: 'gesture', gesture: 'wave' },
            {
              tool: 'speak_segment',
              text: 'Excellent work today! Review your Unit 1 study notes, try the CS301 CO-PO practice paper in the Exam tab, and reach out to DoubtDeskBot anytime after class.',
            },
          ],
        },
      ];

      const lessonScriptMat: LessonScriptMaterialContent = {
        unit_citation: 'Unit 1 · Divide & Conquer and Recurrence Relations',
        generated_at: new Date().toISOString(),
        steps: lessonSteps,
      };

      const nowIso = new Date().toISOString();
      const insMat = db.prepare(
        `INSERT INTO materials (unit_id, type, title, content_json, published, published_at)
         VALUES (?, ?, ?, ?, 1, ?)`
      );
      insMat.run(unitId, 'pptx', 'Divide & Conquer — Lecture Slide Deck', JSON.stringify(slidesContent), nowIso);
      insMat.run(unitId, 'notes', 'Divide & Conquer — Study Notes & Summary', JSON.stringify(notesContent), nowIso);
      insMat.run(unitId, 'manim_video', manimContent.title, JSON.stringify(manimContent), nowIso);
      insMat.run(unitId, 'example', 'Merge Sort Comparison Counter — Verified Example', JSON.stringify(exampleContent), nowIso);
      insMat.run(unitId, 'lesson_script', 'Divide & Conquer — Pre-Compiled 9-Stage Lesson Script', JSON.stringify(lessonScriptMat), nowIso);

      // Create an active live classroom session pre-loaded with step 0
      const sessInfo = db
        .prepare(
          `INSERT INTO sessions (subject_id, unit_id, room_code, title, scheduled_start, status, current_step_index, live_script_json, whiteboard_json)
           VALUES (?, ?, 'LH-101', 'CS301 · Unit 1: Divide & Conquer Live Class', ?, 'live', 0, ?, ?)`
        )
        .run(
          subjectId,
          unitId,
          nowIso,
          JSON.stringify(lessonSteps),
          JSON.stringify([
            {
              id: 'demo-root',
              kind: 'rect',
              x: 80,
              y: 44,
              w: 280,
              h: 64,
              text: 'T(n) = a·T(n/b) + f(n)',
              stroke: '#1D4ED8',
              fill: '#EFF6FF',
              author: 'agent',
            },
          ])
        );
      const sessionId = Number(sessInfo.lastInsertRowid);

      // Seed an active comprehension poll for immediate live voting
      const poll = createPoll(
        sessionId,
        'Which complexity bound matches T(n) = T(n/2) + O(1) for Binary Search?',
        ['Theta(log n) — Ready to continue', 'Theta(n) — Need a quick check', 'Walk through Master Theorem again']
      );
      broadcast({ type: 'poll_updated', poll });

      // Seed a CO-PO mapped approved assessment + sample approved submission + 1 open appeal
      const examQuestions = [
        {
          id: 'Q1',
          unit_title: 'Divide & Conquer and Recurrence Relations',
          marks: 4,
          bloom_level: 'Apply',
          course_outcome: 'CO2',
          program_outcome: 'PO1',
          prompt: 'Apply the Master Theorem to solve T(n) = 2T(n/2) + n and justify which case holds.',
          expected_points: ['Identify a=2, b=2, f(n)=n', 'Compute n^(log_2 2) = n', 'Conclude Case 2 => Theta(n log n)'],
        },
        {
          id: 'Q2',
          unit_title: 'Divide & Conquer and Recurrence Relations',
          marks: 6,
          bloom_level: 'Analyze',
          course_outcome: 'CO3',
          program_outcome: 'PO2',
          prompt: 'State the loop invariant for Binary Search on a sorted array and prove termination in O(log n) steps.',
          expected_points: ['Invariant [lo, hi] preserves target', 'Interval halves each iteration', 'Base termination when lo > hi'],
        },
      ];
      const examRubric = [
        {
          question_id: 'Q1',
          criterion: 'Master Theorem Parameter Identification & Case Proof',
          max_marks: 4,
          excellent_descriptor: 'Correctly states a=2, b=2, critical exponent n^1, and Case 2 Theta(n log n).',
          partial_descriptor: 'States final complexity without showing comparison to n^(log_b a).',
        },
        {
          question_id: 'Q2',
          criterion: 'Loop Invariant & Logarithmic Bound Justification',
          max_marks: 6,
          excellent_descriptor: 'Defines [lo, hi] invariant clearly and proves halving yields floor(log2 n)+1 steps.',
          partial_descriptor: 'Mentions halving without formal invariant maintenance.',
        },
      ];
      const examKey = [
        { question_id: 'Q1', model_answer: 'a=2, b=2 => n^(log_2 2) = n. Since f(n)=Theta(n), Case 2 applies => T(n)=Theta(n log n).' },
        { question_id: 'Q2', model_answer: 'Invariant: if key exists, index in [lo, hi]. Each comparison halves range => T(n)=T(n/2)+O(1)=Theta(log n).' },
      ];

      const assessInfo = db
        .prepare(
          `INSERT INTO assessments (
            subject_id, type, title, blueprint_json, questions_json, rubric_json, answer_key_json,
            workflow_status, faculty_reviewed_by, approved_by_admin, published
          ) VALUES (?, 'exam', 'CS301 Unit 1 — CO–PO Mastery Check', ?, ?, ?, ?, 'approved', ?, 1, 1)`
        )
        .run(
          subjectId,
          JSON.stringify({
            unit_ids: [unitId],
            short_count: 1,
            short_marks: 4,
            long_count: 1,
            long_marks: 6,
            bloom_mix: { remember_understand: 20, apply: 40, analyze_evaluate: 40 },
          }),
          JSON.stringify(examQuestions),
          JSON.stringify(examRubric),
          JSON.stringify(examKey),
          'Dr. Arjun Verma (Faculty Reviewer)'
        );
      const assessmentId = Number(assessInfo.lastInsertRowid);

      const firstStudent = db.prepare('SELECT id FROM students ORDER BY id ASC LIMIT 1').get() as
        | { id: number }
        | undefined;
      if (firstStudent) {
        db.prepare(
          `INSERT OR IGNORE INTO attendance (session_id, student_id, check_in_status, midpoint_status, method, confidence)
           VALUES (?, ?, 'present', 'verified', 'participation_opt_out', 1.0)`
        ).run(sessionId, firstStudent.id);

        const subInfo = db
          .prepare(
            `INSERT INTO submissions (
              assessment_id, student_id, answers_json, score, max_score, confidence,
              feedback_json, faculty_reviewed, needs_admin_review, admin_approved
            ) VALUES (?, ?, ?, 8.5, 10, 0.91, ?, 1, 0, 1)`
          )
          .run(
            assessmentId,
            firstStudent.id,
            JSON.stringify([
              { question_id: 'Q1', answer_text: 'With a=2, b=2, critical term is n. f(n)=n matches Case 2, giving Theta(n log n).' },
              { question_id: 'Q2', answer_text: 'Binary search keeps target inside [lo, hi] and halves the interval each step in O(log n).' },
            ]),
            JSON.stringify({
              summary: 'Strong grasp of Master Theorem Case 2 and logarithmic narrowing.',
              strengths: ['Exact identification of a, b, and Case 2', 'Clear [lo, hi] interval invariant'],
              improvements: ['Explicitly show termination base condition lo > hi for full marks on Q2.'],
              criteria: [
                { question_id: 'Q1', criterion: 'Master Theorem Parameter Identification & Case Proof', awarded_marks: 4, max_marks: 4, comment: 'Complete and accurate.' },
                { question_id: 'Q2', criterion: 'Loop Invariant & Logarithmic Bound Justification', awarded_marks: 4.5, max_marks: 6, comment: 'Invariant stated clearly; base termination line brief.' },
              ],
            })
          );

        const appeal = createAppeal({
          submission_id: Number(subInfo.lastInsertRowid),
          student_id: firstStudent.id,
          original_score: 8.5,
          reason: 'I stated that the search terminates once the interval collapses to zero elements; requesting partial credit review on Q2.',
        });
        broadcast({ type: 'appeal_updated', appeal });
      }

      // Publish official notice from RegistrarBot
      const notice = createNotice({
        title: 'CS301 Vertical-Slice Demo Active — IST Timetable & Maker-Checker Enabled',
        body: 'CS301 Unit 1 pack (pre-compiled 9-stage walking-bot lecture, editable PPTX, CO–PO exam, and revaluation queue) is live for campus evaluation.',
        category: 'academic',
        published_by: 'RegistrarBot · Academic Office',
      });
      broadcast({ type: 'notice_published', notice });

      recordQualityRun('pre_class_prep', true, 1240, 'CS301 Unit 1 (Vertical-Slice Demo)');
      recomputeBehaviorPredictions(subjectId);

      const createdSubject = getSubjectById(subjectId);
      const createdSession = getSessionById(sessionId);
      if (createdSubject) broadcast({ type: 'subject_created', subject: createdSubject });
      if (createdSession) broadcast({ type: 'session_updated', session: createdSession });

      recordAudit(actor.role, 'demo_mode:loaded', String(subjectId), {
        subject_code: 'CS301',
        offline_resilient: true,
      });

      res.status(201).json({
        demo_ready: true,
        already_loaded: false,
        subject: createdSubject,
        session: createdSession,
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // PHASE 1: ADMIN SUBJECT, ACADEMIC STRUCTURE CRUD & SYLLABUS INGESTION
  // ---------------------------------------------------------------------------
  app.post('/api/admin/departments', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const code = String(req.body?.code ?? '').trim();
    const name = String(req.body?.name ?? '').trim();
    const hodName = String(req.body?.hod_name ?? '').trim();
    if (!code || !name || !hodName) {
      res.status(400).json({ error: 'Department code, name, and HOD name are required.' });
      return;
    }
    try {
      const department = createDepartment({ code, name, hod_name: hodName });
      recordAudit(actor.role, 'department:created', String(department.id), { code: department.code });
      res.status(201).json({ department, departments: listDepartments() });
    } catch (err) {
      handleError(res, err, 409);
    }
  });

  app.delete('/api/admin/departments/:id', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const id = parseId(req.params.id);
    if (!id) {
      res.status(400).json({ error: 'Invalid department ID.' });
      return;
    }
    deleteDepartment(id);
    res.json({ deleted: true, departments: listDepartments() });
  });

  app.post('/api/admin/programs', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const departmentId = parseId(req.body?.department_id);
    const code = String(req.body?.code ?? '').trim();
    const name = String(req.body?.name ?? '').trim();
    const durationYears = Number(req.body?.duration_years ?? 4);
    if (!departmentId || !code || !name) {
      res.status(400).json({ error: 'department_id, code, and name are required.' });
      return;
    }
    try {
      const program = createProgram({
        department_id: departmentId,
        code,
        name,
        duration_years: durationYears,
      });
      res.status(201).json({ program, programs: listPrograms() });
    } catch (err) {
      handleError(res, err, 409);
    }
  });

  app.delete('/api/admin/programs/:id', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const id = parseId(req.params.id);
    if (!id) {
      res.status(400).json({ error: 'Invalid program ID.' });
      return;
    }
    deleteProgram(id);
    res.json({ deleted: true, programs: listPrograms() });
  });

  app.post('/api/admin/sections', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    const programId = parseId(req.body?.program_id);
    const name = String(req.body?.name ?? '').trim();
    const semester = String(req.body?.semester ?? '').trim();
    const roomCode = String(req.body?.room_code ?? 'LH-101').trim();
    if (!programId || !name || !semester) {
      res.status(400).json({ error: 'program_id, section name, and semester are required.' });
      return;
    }
    try {
      const section = createSection({
        program_id: programId,
        name,
        semester,
        room_code: roomCode,
      });
      res.status(201).json({ section, sections: listSections() });
    } catch (err) {
      handleError(res, err, 400);
    }
  });

  app.delete('/api/admin/sections/:id', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const id = parseId(req.params.id);
    if (!id) {
      res.status(400).json({ error: 'Invalid section ID.' });
      return;
    }
    deleteSection(id);
    res.json({ deleted: true, sections: listSections() });
  });

  app.post('/api/admin/rooms', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const code = String(req.body?.code ?? '').trim();
    const building = String(req.body?.building ?? '').trim();
    const capacity = Number(req.body?.capacity ?? 60);
    if (!code || !building) {
      res.status(400).json({ error: 'Room code and building are required.' });
      return;
    }
    try {
      const room = createRoom({ code, building, capacity });
      res.status(201).json({ room, rooms: listRooms() });
    } catch (err) {
      handleError(res, err, 409);
    }
  });

  app.delete('/api/admin/rooms/:id', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const id = parseId(req.params.id);
    if (!id) {
      res.status(400).json({ error: 'Invalid room ID.' });
      return;
    }
    deleteRoom(id);
    res.json({ deleted: true, rooms: listRooms() });
  });

  app.get('/api/admin/subjects', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty', 'exam_cell']);
    if (!actor) return;
    res.json({ subjects: listSubjects(false) });
  });

  app.post('/api/admin/subjects', upload.single('syllabus_file'), async (req: Request, res: Response) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    try {
      const code = String(req.body.code ?? '').trim().toUpperCase();
      const name = String(req.body.name ?? '').trim();
      const semester = String(req.body.semester ?? 'Semester 1').trim();
      const credits = Math.max(1, Math.min(8, Number(req.body.credits || 4)));
      const rawVoice = String(req.body.voice_name ?? 'Kore') as VoiceName;
      const voiceName: VoiceName = ALLOWED_VOICES.includes(rawVoice) ? rawVoice : 'Kore';
      const departmentId = req.body.department_id ? parseId(req.body.department_id) : null;
      const pastedText = String(req.body.syllabus_text ?? '').trim();

      if (!code || !name) {
        res.status(400).json({ error: 'Subject code and subject name are required.' });
        return;
      }

      const file = req.file;
      if (!file && !pastedText) {
        res.status(400).json({
          error: 'Please upload a syllabus PDF/DOCX/TXT file or paste syllabus content.',
        });
        return;
      }

      const filename = file ? path.basename(file.originalname) : `${code.toLowerCase()}_syllabus.txt`;
      const isPdf = Boolean(file && (file.mimetype === 'application/pdf' || /\.pdf$/i.test(file.originalname)));
      const isDocx = Boolean(
        file &&
          (file.mimetype === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
            /\.docx$/i.test(file.originalname))
      );

      let textFromFile = '';
      if (file && isDocx) {
        const extracted = await mammoth.extractRawText({ buffer: file.buffer });
        textFromFile = extracted.value ?? '';
      } else if (file && !isPdf) {
        textFromFile = file.buffer.toString('utf-8');
      }

      const combinedText = [pastedText, textFromFile].filter(Boolean).join('\n\n');

      const parsed = await ingestSyllabusAgent({
        subjectCode: code,
        subjectName: name,
        semester,
        fileBuffer: isPdf ? file?.buffer : undefined,
        mimeType: isPdf ? 'application/pdf' : file?.mimetype,
        rawText: combinedText,
      });

      if (!parsed.units || parsed.units.length === 0) {
        res.status(422).json({
          error: 'Could not extract structured units from the provided syllabus.',
        });
        return;
      }

      const insertSubj = db.prepare(
        `INSERT INTO subjects (code, name, semester, credits, voice_name, department_id, syllabus_filename, syllabus_text)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?)`
      );
      const info = insertSubj.run(
        code,
        name,
        semester,
        credits,
        voiceName,
        departmentId,
        filename,
        parsed.extracted_text || combinedText
      );
      const subjectId = Number(info.lastInsertRowid);

      const insertUnit = db.prepare(
        `INSERT INTO units (subject_id, unit_number, title, topics_json, learning_outcomes_json, prep_status)
         VALUES (?, ?, ?, ?, ?, 'pending')`
      );
      const tx = db.transaction(() => {
        for (const u of parsed.units) {
          insertUnit.run(
            subjectId,
            u.unit_number,
            u.title,
            JSON.stringify(u.topics ?? []),
            JSON.stringify(u.learning_outcomes ?? [])
          );
        }
      });
      tx();

      await indexSyllabusChunks(subjectId, parsed.units, parsed.extracted_text || combinedText);
      recomputeBehaviorPredictions(subjectId);

      const persona = createSubjectPersona(subjectId, code, name, voiceName);
      broadcast({ type: 'persona_updated', persona });

      const createdSubject = getSubjectById(subjectId);
      const firstUnit = createdSubject?.units?.[0] ?? null;
      const prepAt = new Date(Date.now() + 60 * 60 * 1000).toISOString();
      const analyticsAt = new Date(Date.now() + 12 * 60 * 60 * 1000).toISOString();

      const insJob = db.prepare(
        `INSERT INTO timetable_jobs (subject_id, unit_id, room_code, job_type, label, scheduled_at, misfire_grace_minutes, auto_publish, enabled, status)
         VALUES (?, ?, 'LH-101', ?, ?, ?, 15, ?, 1, 'scheduled')`
      );
      if (firstUnit) {
        const j1 = insJob.run(
          subjectId,
          firstUnit.id,
          'pre_class_prep',
          `${code} · Auto-Prep Unit ${firstUnit.unit_number}`,
          prepAt,
          0
        );
        const job1 = getTimetableJobById(Number(j1.lastInsertRowid));
        if (job1) broadcast({ type: 'job_updated', job: job1 });
      }
      const j2 = insJob.run(
        subjectId,
        null,
        'nightly_analytics',
        `${code} · Nightly MentorBot Forecast`,
        analyticsAt,
        1
      );
      const job2 = getTimetableJobById(Number(j2.lastInsertRowid));
      if (job2) broadcast({ type: 'job_updated', job: job2 });

      recordAudit(actor.role, 'subject:created', String(subjectId), {
        code,
        name,
        units: parsed.units.length,
        bot_name: persona.bot_name,
        teaching_style: persona.teaching_style,
      });

      if (createdSubject) {
        broadcast({ type: 'subject_created', subject: createdSubject });
      }
      res.status(201).json({ subject: createdSubject });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.delete('/api/admin/subjects/:subjectId', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const subjectId = parseId(req.params.subjectId);
    if (!subjectId) {
      res.status(400).json({ error: 'Invalid subject ID.' });
      return;
    }
    const existing = getSubjectById(subjectId);
    db.prepare('DELETE FROM subjects WHERE id = ?').run(subjectId);
    if (existing) {
      recordAudit(actor.role, 'subject:deleted', String(subjectId), {
        code: existing.code,
        name: existing.name,
      });
    }
    res.json({ deleted: true, subject_id: subjectId });
  });

  // ---------------------------------------------------------------------------
  // BOT PERSONA STUDIO (FIXED PERSONALITY) & AUTONOMOUS IST SCHEDULER ROUTES
  // ---------------------------------------------------------------------------
  app.patch('/api/admin/personas/:personaId', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const personaId = parseId(req.params.personaId);
    if (!personaId) {
      res.status(400).json({ error: 'Invalid persona ID.' });
      return;
    }
    const existing = getPersonaById(personaId);
    if (!existing) {
      res.status(404).json({ error: 'Bot persona not found.' });
      return;
    }
    try {
      const patch = validatePersonaPatch((req.body ?? {}) as Record<string, unknown>);
      const nextName = patch.bot_name ?? existing.bot_name;
      const nextShape = patch.shape ?? existing.shape;
      const nextColor = patch.color_hex ?? existing.color_hex;
      const nextAccent = patch.accent_hex ?? existing.accent_hex;
      const nextVoice = patch.voice_id ?? existing.voice_id;
      const nextStyle = patch.teaching_style ?? existing.teaching_style;
      const nextCatchphrase = patch.catchphrase ?? existing.catchphrase;

      let nextPrompt = patch.persona_prompt ?? existing.persona_prompt;
      if (existing.subject_id) {
        const subj = getSubjectById(existing.subject_id);
        if (subj && (patch.bot_name || patch.teaching_style || patch.catchphrase)) {
          nextPrompt = buildPersonaSystemPrompt({
            botName: nextName,
            subjectCode: subj.code,
            subjectName: subj.name,
            teachingStyle: nextStyle,
            catchphrase: nextCatchphrase,
          });
        }
      }

      db.prepare(
        `UPDATE agent_personas
         SET bot_name = ?, shape = ?, color_hex = ?, accent_hex = ?, voice_id = ?, teaching_style = ?, catchphrase = ?, persona_prompt = ?
         WHERE id = ?`
      ).run(
        nextName,
        nextShape,
        nextColor,
        nextAccent,
        nextVoice,
        nextStyle,
        nextCatchphrase,
        nextPrompt,
        personaId
      );

      if (existing.subject_id && patch.voice_id) {
        db.prepare('UPDATE subjects SET voice_name = ? WHERE id = ?').run(
          nextVoice,
          existing.subject_id
        );
      }

      const updated = getPersonaById(personaId);
      if (updated) {
        broadcast({ type: 'persona_updated', persona: updated });
        recordAudit(actor.role, 'persona:customized', String(personaId), {
          bot_name: updated.bot_name,
          teaching_style: updated.teaching_style,
          voice_id: updated.voice_id,
        });
      }
      res.json({ persona: updated });
    } catch (err) {
      handleError(res, err, 400);
    }
  });

  app.get('/api/admin/timetable', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    res.json({ jobs: listTimetableJobs(), holidays: listHolidays() });
  });

  app.post('/api/admin/timetable', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const subjectId = parseId(req.body?.subject_id);
    const unitId = req.body?.unit_id ? parseId(req.body.unit_id) : null;
    const rawType = String(req.body?.job_type ?? '');
    const roomCode = String(req.body?.room_code ?? 'LH-101').trim().toUpperCase().slice(0, 16) || 'LH-101';
    const graceMins = Math.max(5, Math.min(120, Number(req.body?.misfire_grace_minutes ?? 15)));
    const allowedTypes: TimetableJob['job_type'][] = [
      'pre_class_prep',
      'live_class',
      'post_class_assignment',
      'nightly_analytics',
    ];
    if (!subjectId || !allowedTypes.includes(rawType as TimetableJob['job_type'])) {
      res.status(400).json({ error: 'Valid subject_id and job_type are required.' });
      return;
    }
    const subject = getSubjectById(subjectId);
    if (!subject) {
      res.status(404).json({ error: 'Subject not found.' });
      return;
    }
    const jobType = rawType as TimetableJob['job_type'];
    const scheduledAt =
      typeof req.body?.scheduled_at === 'string' && !Number.isNaN(Date.parse(req.body.scheduled_at))
        ? new Date(req.body.scheduled_at).toISOString()
        : new Date(Date.now() + 15 * 60 * 1000).toISOString();
    const autoPublishFlag = req.body?.auto_publish ? 1 : 0;
    const unit = unitId ? getUnitById(unitId) : null;
    const label =
      String(req.body?.label ?? '').trim() ||
      `${subject.code} · ${jobType.replace(/_/g, ' ')}${unit ? ` (Unit ${unit.unit_number})` : ''}`;

    const info = db
      .prepare(
        `INSERT INTO timetable_jobs (subject_id, unit_id, room_code, job_type, label, scheduled_at, misfire_grace_minutes, auto_publish, enabled, status)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, 'scheduled')`
      )
      .run(subjectId, unit?.id ?? null, roomCode, jobType, label, scheduledAt, graceMins, autoPublishFlag);

    const job = getTimetableJobById(Number(info.lastInsertRowid));
    if (job) {
      broadcast({ type: 'job_updated', job });
      recordAudit(actor.role, 'timetable:scheduled', String(job.id), {
        job_type: job.job_type,
        subject_code: subject.code,
        room_code: roomCode,
        misfire_grace_minutes: graceMins,
      });
    }
    res.status(201).json({ job });
  });

  app.post('/api/admin/timetable/check-clashes', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    const timetableBot = getSystemPersona('timetable');
    emitBotState(timetableBot, 'grading', 'Auditing room schedule for overlaps');

    const jobs = listTimetableJobs();
    const clashes = detectTimetableClashes(jobs);
    const istDate = getIstDateString();
    const todayHoliday = isIstHoliday(istDate);

    recordAudit(actor.role, 'timetable_bot:clash_check', istDate, {
      jobs_checked: jobs.length,
      clashes_found: clashes.length,
      holiday_today: todayHoliday?.name ?? null,
    });

    setTimeout(() => emitBotState(timetableBot, 'idle'), 1800);
    res.json({
      checked_at: new Date().toISOString(),
      ist_date: istDate,
      holiday_today: todayHoliday,
      clashes,
    });
  });

  app.post(
    '/api/admin/calendar/upload',
    upload.single('calendar_file'),
    async (req: Request, res: Response) => {
      const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
      if (!actor) return;
      try {
        const singleDate = String(req.body?.holiday_date ?? '').trim();
        const singleName = String(req.body?.name ?? '').trim();
        const rawText = String(req.body?.raw_text ?? '').trim();
        const file = req.file;

        const entries: Array<{ holiday_date: string; name: string }> = [];
        if (singleDate && singleName) {
          entries.push({ holiday_date: singleDate, name: singleName });
        }

        if (file || rawText) {
          const isPdf = Boolean(
            file && (file.mimetype === 'application/pdf' || /\.pdf$/i.test(file.originalname))
          );
          const isDocx = Boolean(
            file &&
              (file.mimetype ===
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
                /\.docx$/i.test(file.originalname))
          );
          let fileText = '';
          if (file && isDocx) {
            const extracted = await mammoth.extractRawText({ buffer: file.buffer });
            fileText = extracted.value ?? '';
          } else if (file && !isPdf) {
            fileText = file.buffer.toString('utf-8');
          }
          const combined = [rawText, fileText].filter(Boolean).join('\n');
          const parsed = await parseAcademicCalendarAgent({
            fileBuffer: isPdf ? file?.buffer : undefined,
            mimeType: isPdf ? 'application/pdf' : file?.mimetype,
            rawText: combined,
          });
          for (const h of parsed.holidays ?? []) {
            if (/^\d{4}-\d{2}-\d{2}$/.test(h.holiday_date) && h.name?.trim()) {
              entries.push({ holiday_date: h.holiday_date.trim(), name: h.name.trim() });
            }
          }
        }

        if (entries.length === 0) {
          res.status(400).json({
            error:
              'Provide a valid holiday date/name, CSV/text lines (YYYY-MM-DD, Holiday Name), or upload an Academic Calendar PDF/DOCX/CSV.',
          });
          return;
        }

        const saved = entries.map((e) => upsertHoliday(e.holiday_date, e.name));
        recordAudit(actor.role, 'calendar:uploaded', getIstDateString(), {
          added_count: saved.length,
          source: file ? path.basename(file.originalname) : 'manual/text',
        });

        res.status(201).json({
          added: saved,
          holidays: listHolidays(),
        });
      } catch (err) {
        handleError(res, err, 400);
      }
    }
  );

  app.delete('/api/admin/calendar/:holidayId', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const holidayId = parseId(req.params.holidayId);
    if (!holidayId) {
      res.status(400).json({ error: 'Invalid holiday ID.' });
      return;
    }
    deleteHoliday(holidayId);
    recordAudit(actor.role, 'calendar:holiday_deleted', String(holidayId), {});
    res.json({ ok: true, holidays: listHolidays() });
  });

  app.post(
    '/api/admin/timetable/upload',
    upload.single('timetable_file'),
    async (req: Request, res: Response) => {
      const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
      if (!actor) return;
      try {
        const targetDateInput = String(req.body?.target_date ?? '').trim();
        const defaultIstDate = /^\d{4}-\d{2}-\d{2}$/.test(targetDateInput)
          ? targetDateInput
          : getIstDateString();
        const rawText = String(req.body?.raw_text ?? '').trim();
        const file = req.file;

        if (!file && !rawText) {
          res.status(400).json({
            error:
              'Upload a Daily Timetable file (.pdf, .docx, .csv, .txt) or paste daily schedule lines.',
          });
          return;
        }

        const isPdf = Boolean(
          file && (file.mimetype === 'application/pdf' || /\.pdf$/i.test(file.originalname))
        );
        const isDocx = Boolean(
          file &&
            (file.mimetype ===
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
              /\.docx$/i.test(file.originalname))
        );
        let fileText = '';
        if (file && isDocx) {
          const extracted = await mammoth.extractRawText({ buffer: file.buffer });
          fileText = extracted.value ?? '';
        } else if (file && !isPdf) {
          fileText = file.buffer.toString('utf-8');
        }
        const combined = [rawText, fileText].filter(Boolean).join('\n');

        const parsed = await parseDailyTimetableAgent({
          fileBuffer: isPdf ? file?.buffer : undefined,
          mimeType: isPdf ? 'application/pdf' : file?.mimetype,
          rawText: combined,
          defaultIstDate,
        });

        const allSubjects = listSubjects(false);
        const createdJobs: TimetableJob[] = [];
        const createdSessions: ClassroomSession[] = [];
        const skipped: string[] = [];

        for (const slot of parsed.slots ?? []) {
          const code = String(slot.subject_code ?? '').trim().toUpperCase();
          const subj = allSubjects.find((s) => s.code.toUpperCase() === code);
          if (!subj) {
            skipped.push(`Skipped unknown subject "${code}" at ${slot.start_time} (${slot.room_code}).`);
            continue;
          }

          const istDate =
            slot.ist_date && /^\d{4}-\d{2}-\d{2}$/.test(slot.ist_date)
              ? slot.ist_date
              : defaultIstDate;
          const timeMatch = String(slot.start_time ?? '').match(/^(\d{1,2}):(\d{2})$/);
          if (!timeMatch) {
            skipped.push(`Skipped invalid time "${slot.start_time}" for ${code}.`);
            continue;
          }
          const hh = timeMatch[1].padStart(2, '0');
          const mm = timeMatch[2].padStart(2, '0');
          const scheduledIso = new Date(`${istDate}T${hh}:${mm}:00+05:30`).toISOString();
          const roomCode = String(slot.room_code || 'LH-101').trim().toUpperCase().slice(0, 16);

          const units = subj.units ?? [];
          const query = (slot.topic_or_unit ?? '').toLowerCase();
          const unit =
            units.find(
              (u) =>
                query &&
                (u.title.toLowerCase().includes(query) ||
                  query.includes(`unit ${u.unit_number}`) ||
                  u.topics.some((t) => query.includes(t.toLowerCase())))
            ) ?? units[0];

          const label = `${subj.code} · ${slot.topic_or_unit || unit?.title || 'Daily Timetable Class'}`;

          const jobInfo = db
            .prepare(
              `INSERT INTO timetable_jobs (subject_id, unit_id, room_code, job_type, label, scheduled_at, misfire_grace_minutes, auto_publish, enabled, status)
               VALUES (?, ?, ?, 'live_class', ?, ?, 20, 1, 1, 'scheduled')`
            )
            .run(subj.id, unit?.id ?? null, roomCode, label, scheduledIso);
          const job = getTimetableJobById(Number(jobInfo.lastInsertRowid));
          if (job) {
            createdJobs.push(job);
            broadcast({ type: 'job_updated', job });
          }

          if (unit) {
            const sessInfo = db
              .prepare(
                `INSERT INTO sessions (subject_id, unit_id, room_code, title, scheduled_start, status)
                 VALUES (?, ?, ?, ?, ?, 'scheduled')`
              )
              .run(subj.id, unit.id, roomCode, label, scheduledIso);
            const sess = getSessionById(Number(sessInfo.lastInsertRowid));
            if (sess) {
              createdSessions.push(sess);
              broadcast({ type: 'session_updated', session: sess });
            }
          }
        }

        const allJobs = listTimetableJobs();
        const clashes = detectTimetableClashes(allJobs);
        recordAudit(actor.role, 'timetable:bulk_uploaded', defaultIstDate, {
          created_jobs: createdJobs.length,
          created_sessions: createdSessions.length,
          clashes_found: clashes.length,
          source: file ? path.basename(file.originalname) : 'text/csv',
        });

        res.status(201).json({
          created_jobs: createdJobs,
          created_sessions: createdSessions,
          skipped,
          clashes,
          jobs: allJobs,
        });
      } catch (err) {
        handleError(res, err, 400);
      }
    }
  );

  app.patch('/api/admin/timetable/:jobId', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const jobId = parseId(req.params.jobId);
    if (!jobId) {
      res.status(400).json({ error: 'Invalid job ID.' });
      return;
    }
    const existing = getTimetableJobById(jobId);
    if (!existing) {
      res.status(404).json({ error: 'Scheduled job not found.' });
      return;
    }

    const nextEnabled =
      req.body?.enabled !== undefined ? (req.body.enabled ? 1 : 0) : existing.enabled ? 1 : 0;
    const nextAutoPublish =
      req.body?.auto_publish !== undefined
        ? req.body.auto_publish
          ? 1
          : 0
        : existing.auto_publish
          ? 1
          : 0;
    const nextStatus = req.body?.reset_status === true ? 'scheduled' : existing.status;

    db.prepare(
      'UPDATE timetable_jobs SET enabled = ?, auto_publish = ?, status = ? WHERE id = ?'
    ).run(nextEnabled, nextAutoPublish, nextStatus, jobId);

    const updated = getTimetableJobById(jobId);
    if (updated) {
      broadcast({ type: 'job_updated', job: updated });
    }
    res.json({ job: updated });
  });

  app.delete('/api/admin/timetable/:jobId', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    const jobId = parseId(req.params.jobId);
    if (!jobId) {
      res.status(400).json({ error: 'Invalid job ID.' });
      return;
    }
    db.prepare('DELETE FROM timetable_jobs WHERE id = ?').run(jobId);
    res.json({ deleted: true, job_id: jobId });
  });

  // ---------------------------------------------------------------------------
  // UNIVERSITY NOTICES (RegistrarBot) & QUALITY REPORT (QualityBot)
  // ---------------------------------------------------------------------------
  app.post('/api/admin/notices', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty', 'exam_cell']);
    if (!actor) return;
    const registrarBot = getSystemPersona('registrar');
    try {
      const input = validateNoticeInput((req.body ?? {}) as Record<string, unknown>);
      emitBotState(registrarBot, 'speaking', `Publishing circular: ${input.title}`);
      const notice = createNotice({
        ...input,
        published_by: `${actor.name} via RegistrarBot`,
      });
      broadcast({ type: 'notice_published', notice });
      recordAudit(actor.role, 'registrar_bot:notice_published', String(notice.id), {
        title: notice.title,
        category: notice.category,
      });
      setTimeout(() => emitBotState(registrarBot, 'idle'), 2000);
      res.status(201).json({ notice });
    } catch (err) {
      emitBotState(registrarBot, 'idle');
      handleError(res, err, 400);
    }
  });

  app.get('/api/admin/quality-report', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    const qualityBot = getSystemPersona('quality');
    emitBotState(qualityBot, 'grading', 'Compiling HOD quality report');
    const summary = getQualitySummary();
    setTimeout(() => emitBotState(qualityBot, 'idle'), 1500);
    res.json({
      quality: summary,
      timezone: 'Asia/Kolkata',
      generated_at: new Date().toISOString(),
    });
  });

  app.get('/api/admin/audit-logs', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod']);
    if (!actor) return;
    res.json({ audit_logs: listAuditLogs(60) });
  });

  // ---------------------------------------------------------------------------
  // PHASE 2: PRE-CLASS PREPARATION AGENT & MAKER-CHECKER REVIEW QUEUE
  // ---------------------------------------------------------------------------
  app.post('/api/admin/units/:unitId/prepare', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const unitId = parseId(req.params.unitId);
    if (!unitId) {
      res.status(400).json({ error: 'Invalid unit ID.' });
      return;
    }

    const unit = getUnitById(unitId);
    if (!unit) {
      res.status(404).json({ error: 'Unit not found.' });
      return;
    }
    const subject = getSubjectById(unit.subject_id);
    if (!subject) {
      res.status(404).json({ error: 'Subject not found.' });
      return;
    }

    const autoPublish = Boolean(req.body?.auto_publish ?? unit.auto_publish);
    const prepBot = getSystemPersona('prep');
    const subjectBot = getPersonaBySubject(subject.id);
    const startedAt = Date.now();

    try {
      emitBotState(prepBot, 'prepping', `Authoring ${subject.code} Unit ${unit.unit_number}`);
      emitBotState(subjectBot, 'prepping', `Compiling slides, clip & 9-stage script for ${unit.title}`);

      db.prepare("UPDATE units SET prep_status = 'prepping', auto_publish = ? WHERE id = ?").run(
        autoPublish ? 1 : 0,
        unitId
      );
      const preppingUnit = getUnitById(unitId);
      if (preppingUnit) broadcast({ type: 'unit_updated', unit: preppingUnit });

      const prepResult = await runPreClassPrepAgent(subject, unit);
      const publishedFlag = autoPublish ? 1 : 0;
      const publishedAt = autoPublish ? new Date().toISOString() : null;

      const delOld = db.prepare('DELETE FROM materials WHERE unit_id = ?');
      const insMat = db.prepare(
        `INSERT INTO materials (unit_id, type, title, content_json, published, published_at)
         VALUES (?, ?, ?, ?, ?, ?)`
      );

      const tx = db.transaction(() => {
        delOld.run(unitId);
        insMat.run(
          unitId,
          'pptx',
          `${unit.title} — Lecture Slide Deck`,
          JSON.stringify(prepResult.slides),
          publishedFlag,
          publishedAt
        );
        insMat.run(
          unitId,
          'notes',
          `${unit.title} — Study Notes & Summary`,
          JSON.stringify(prepResult.notes),
          publishedFlag,
          publishedAt
        );
        insMat.run(
          unitId,
          'manim_video',
          prepResult.manim.title || `${unit.title} — Concept Animation`,
          JSON.stringify(prepResult.manim),
          publishedFlag,
          publishedAt
        );
        insMat.run(
          unitId,
          'example',
          `${unit.title} — Verified Worked Example`,
          JSON.stringify(prepResult.example),
          publishedFlag,
          publishedAt
        );
        insMat.run(
          unitId,
          'lesson_script',
          `${unit.title} — Pre-Compiled 9-Stage Lesson Script`,
          JSON.stringify(prepResult.lessonScript),
          publishedFlag,
          publishedAt
        );
      });
      tx();

      const nextStatus = autoPublish ? 'published' : 'draft';
      db.prepare(
        'UPDATE units SET prep_status = ?, faculty_reviewed_by = NULL, hod_approved_by = NULL WHERE id = ?'
      ).run(nextStatus, unitId);

      recordQualityRun(
        'pre_class_prep',
        true,
        Date.now() - startedAt,
        `${subject.code} Unit ${unit.unit_number}`
      );

      const updatedUnit = getUnitById(unitId);
      if (updatedUnit) {
        broadcast({ type: 'unit_updated', unit: updatedUnit });
        if (autoPublish && updatedUnit.materials) {
          for (const mat of updatedUnit.materials) {
            broadcast({
              type: 'material_published',
              unit_id: unitId,
              subject_id: subject.id,
              material: mat,
            });
          }
        }
      }

      emitBotState(prepBot, 'celebrating', 'Pre-class pack & lesson script ready');
      emitBotState(subjectBot, 'idle');
      setTimeout(() => emitBotState(prepBot, 'idle'), 3000);

      recordAudit('prep_agent', 'unit:prepared', String(unitId), {
        subject_code: subject.code,
        unit_number: unit.unit_number,
        status: nextStatus,
        precompiled_script_steps: prepResult.lessonScript.steps.length,
      });

      res.json({ unit: updatedUnit });
    } catch (err) {
      const formatted = formatGeminiError(err);
      recordQualityRun(
        'pre_class_prep',
        false,
        Date.now() - startedAt,
        formatted.message || 'Prep failed'
      );
      emitBotState(prepBot, 'idle');
      emitBotState(subjectBot, 'idle');
      const currentUnit = getUnitById(unitId);
      const hasPublished = (currentUnit?.materials ?? []).some((m) => m.published);
      const restoredStatus = hasPublished
        ? 'published'
        : (currentUnit?.materials?.length ?? 0) > 0
          ? 'draft'
          : 'pending';
      db.prepare('UPDATE units SET prep_status = ? WHERE id = ?').run(restoredStatus, unitId);
      const restoredUnit = getUnitById(unitId);
      if (restoredUnit) broadcast({ type: 'unit_updated', unit: restoredUnit });
      handleError(res, formatted);
    }
  });

  // Maker-Checker Step 1: Faculty Review of Unit Prep Pack
  app.post('/api/admin/units/:unitId/faculty-review', (req, res) => {
    const actor = requireRoles(req, res, ['faculty', 'hod', 'admin']);
    if (!actor) return;

    const unitId = parseId(req.params.unitId);
    if (!unitId) {
      res.status(400).json({ error: 'Invalid unit ID.' });
      return;
    }
    const unit = getUnitById(unitId);
    if (!unit) {
      res.status(404).json({ error: 'Unit not found.' });
      return;
    }

    db.prepare(
      "UPDATE units SET prep_status = 'faculty_reviewed', faculty_reviewed_by = ? WHERE id = ?"
    ).run(actor.name, unitId);

    const updated = getUnitById(unitId);
    if (updated) {
      broadcast({ type: 'unit_updated', unit: updated });
      recordAudit(actor.role, 'unit:faculty_reviewed', String(unitId), {
        reviewer: actor.name,
        unit_title: updated.title,
      });
    }
    res.json({ unit: updated });
  });

  // Maker-Checker Step 2: HOD/Admin Final Publish to Student Portal
  app.post('/api/admin/units/:unitId/publish', (req, res) => {
    const actor = requireRoles(req, res, ['hod', 'admin']);
    if (!actor) return;

    const unitId = parseId(req.params.unitId);
    if (!unitId) {
      res.status(400).json({ error: 'Invalid unit ID.' });
      return;
    }
    const unit = getUnitById(unitId);
    if (!unit) {
      res.status(404).json({ error: 'Unit not found.' });
      return;
    }

    const now = new Date().toISOString();
    db.prepare('UPDATE materials SET published = 1, published_at = ? WHERE unit_id = ?').run(
      now,
      unitId
    );
    db.prepare(
      "UPDATE units SET prep_status = 'published', hod_approved_by = ? WHERE id = ?"
    ).run(actor.name, unitId);

    const updated = getUnitById(unitId);
    if (updated) {
      broadcast({ type: 'unit_updated', unit: updated });
      for (const mat of updated.materials ?? []) {
        broadcast({
          type: 'material_published',
          unit_id: unitId,
          subject_id: updated.subject_id,
          material: mat,
        });
      }
      const subjectBot = getPersonaBySubject(updated.subject_id);
      emitBotState(subjectBot, 'celebrating', 'Pack approved & published to students');
      setTimeout(() => emitBotState(subjectBot, 'idle'), 2500);
      recordAudit(actor.role, 'unit:hod_published', String(unitId), {
        approver: actor.name,
        unit_title: updated.title,
        materials_count: updated.materials?.length ?? 0,
      });
    }
    res.json({ unit: updated });
  });

  // Download editable .pptx file built with pptxgenjs (Auth + Published Gate for Students)
  app.get('/api/materials/:materialId/download.pptx', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const materialId = parseId(req.params.materialId);
    if (!materialId) {
      res.status(400).json({ error: 'Invalid material ID.' });
      return;
    }
    try {
      const mat = getMaterialById(materialId);
      if (!mat || mat.type !== 'pptx') {
        res.status(404).json({ error: 'Slide deck material not found.' });
        return;
      }
      const unit = getUnitById(mat.unit_id);
      if (actor.role === 'student' && (!mat.published || !unit || unit.prep_status !== 'published')) {
        res.status(403).json({
          error: 'This presentation awaits Faculty review and HOD approval before students can download it.',
        });
        return;
      }
      const subject = unit ? getSubjectById(unit.subject_id) : null;
      const buffer = await buildPptxBuffer(
        subject?.code || 'COURSE',
        subject?.name || 'Smart Classroom',
        unit?.title || 'Unit',
        mat.content as SlidesMaterialContent
      );
      const safeFile = `${(subject?.code || 'slides').replace(/[^a-zA-Z0-9_-]/g, '')}_unit${unit?.unit_number ?? 1}.pptx`;
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${safeFile}"`);
      res.send(buffer);
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // PHASE 3: LIVE CLASSROOM SESSIONS, WALKING BOT STAGE, POLLS, TTS & Q&A
  // ---------------------------------------------------------------------------
  app.post('/api/admin/sessions', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const subjectId = parseId(req.body?.subject_id);
    const unitId = parseId(req.body?.unit_id);
    const title = String(req.body?.title ?? '').trim();
    const roomCode = String(req.body?.room_code ?? 'LH-101').trim().toUpperCase().slice(0, 16) || 'LH-101';
    const scheduledStart = String(req.body?.scheduled_start ?? new Date().toISOString());

    if (!subjectId || !unitId) {
      res.status(400).json({ error: 'Valid subject_id and unit_id are required.' });
      return;
    }
    const unit = getUnitById(unitId);
    if (!unit) {
      res.status(404).json({ error: 'Unit not found.' });
      return;
    }

    const sessionTitle = title || `Unit ${unit.unit_number}: ${unit.title}`;
    const info = db
      .prepare(
        `INSERT INTO sessions (subject_id, unit_id, room_code, title, scheduled_start, status)
         VALUES (?, ?, ?, ?, ?, 'scheduled')`
      )
      .run(subjectId, unitId, roomCode, sessionTitle, scheduledStart);

    const session = getSessionById(Number(info.lastInsertRowid));
    if (session) broadcast({ type: 'session_updated', session });
    res.status(201).json({ session });
  });

  async function startLiveSessionInternal(sessionId: number, withTts = true) {
    const session = getSessionById(sessionId);
    if (!session) throw new Error('Session not found.');
    const subject = getSubjectById(session.subject_id);
    const unit = getUnitById(session.unit_id);
    if (!subject || !unit) throw new Error('Subject or unit missing.');

    const subjectBot = getPersonaBySubject(subject.id);
    emitBotState(subjectBot, 'prepping', `Launching ${subject.code} live session`);

    let script = session.live_script;
    if (!script || script.length === 0) {
      // Zero-latency path: reuse pre-compiled 9-stage lesson script if already prepared
      const materials = listMaterialsByUnit(unit.id, false);
      const precompiled = materials.find((m) => m.type === 'lesson_script');
      if (precompiled) {
        const parsed = precompiled.content as LessonScriptMaterialContent;
        if (Array.isArray(parsed.steps) && parsed.steps.length > 0) {
          script = parsed.steps;
        }
      }
      if (!script || script.length === 0) {
        script = await generateLiveLessonScript({ subject, unit, materials });
      }
    }

    db.prepare(
      `UPDATE sessions
       SET status = 'live', current_step_index = 0, live_script_json = ?, whiteboard_json = '[]'
       WHERE id = ?`
    ).run(JSON.stringify(script), sessionId);

    db.prepare(
      "UPDATE materials SET published = 1, published_at = COALESCE(published_at, datetime('now')) WHERE unit_id = ?"
    ).run(unit.id);

    const updated = getSessionById(sessionId);
    if (updated) {
      broadcast({ type: 'session_updated', session: updated });
    }

    recordAudit('live_agent', 'session:started', String(sessionId), {
      subject_code: subject.code,
      unit_title: unit.title,
      precompiled_steps: script.length,
    });

    const stepResult = await executeSessionStep(sessionId, 0, withTts);
    return { session: getSessionById(sessionId), step_result: stepResult };
  }

  const schedulerCallbacks = {
    broadcast,
    startLiveSession: async (sid: number, tts: boolean) => {
      await startLiveSessionInternal(sid, tts);
    },
  };

  app.post('/api/admin/timetable/:jobId/run', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const jobId = parseId(req.params.jobId);
    if (!jobId) {
      res.status(400).json({ error: 'Invalid job ID.' });
      return;
    }
    try {
      const job = await executeTimetableJob(jobId, schedulerCallbacks, { manualTrigger: true });
      if (!job) {
        res.status(404).json({ error: 'Scheduled job not found.' });
        return;
      }
      res.json({ job });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/admin/sessions/:sessionId/start', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const sessionId = parseId(req.params.sessionId);
    if (!sessionId) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    try {
      const result = await startLiveSessionInternal(sessionId, Boolean(req.body?.with_tts ?? true));
      res.json(result);
    } catch (err) {
      handleError(res, err);
    }
  });

  async function executeSessionStep(sessionId: number, stepIndex: number, withTts = true) {
    const session = getSessionById(sessionId);
    if (!session) throw new Error('Session not found.');

    const step = session.live_script[stepIndex];
    if (!step) throw new Error('Teaching step not found.');

    const subjectBot = getPersonaBySubject(session.subject_id);
    const speakerLabel = subjectBot
      ? `${subjectBot.bot_name} (${session.subject_code})`
      : `${session.subject_code} Faculty Agent`;

    db.prepare('UPDATE sessions SET current_step_index = ? WHERE id = ?').run(stepIndex, sessionId);

    let captionText = '';
    let audioPayload: { audioBase64: string; mimeType: string } | null = null;
    let codeResult: { code: string; stdout: string; error?: string; explanation: string } | null = null;

    let stageZone: StageZone = 'podium';
    let pointElementId: string | null = null;
    let gesture: BotGesture = 'none';
    let emote: BotEmote = 'smile';

    for (const call of step.tool_calls) {
      if (call.tool === 'walk_to') {
        stageZone = call.zone;
      } else if (call.tool === 'point_at') {
        pointElementId = call.element_id;
      } else if (call.tool === 'gesture') {
        gesture = call.gesture;
      } else if (call.tool === 'emote') {
        emote = call.emote;
      } else if (call.tool === 'slide_change') {
        broadcast({ type: 'slide_change', session_id: sessionId, slide_index: call.slide_index });
      } else if (call.tool === 'speak_segment') {
        captionText = call.text;
        emitBotState(subjectBot, 'speaking', call.text.slice(0, 80));
        broadcast({
          type: 'caption_update',
          session_id: sessionId,
          speaker: speakerLabel,
          text: call.text,
          citation: step.syllabus_citation,
          step_index: stepIndex,
        });
        if (withTts) {
          try {
            audioPayload = await synthesizeFacultySpeech(call.text, session.voice_name || 'Kore');
            broadcast({
              type: 'audio_chunk',
              session_id: sessionId,
              audio_base64: audioPayload.audioBase64,
              mime_type: audioPayload.mimeType,
              caption: call.text,
            });
          } catch {
            // Caption already broadcast cleanly even if TTS offline
          }
        }
      } else if (call.tool === 'draw_on_whiteboard') {
        emitBotState(subjectBot, 'drawing', `Sketching ${step.title}`);
        const fresh = getSessionById(sessionId);
        const existing = fresh?.whiteboard ?? [];
        const existingIds = new Set(existing.map((e) => e.id));
        const sanitized = validateWhiteboardBatch(call.elements, 'agent');
        const novel = sanitized.filter((e) => !existingIds.has(e.id));
        const merged = [...existing, ...novel];
        db.prepare('UPDATE sessions SET whiteboard_json = ? WHERE id = ?').run(
          JSON.stringify(merged),
          sessionId
        );
        broadcast({
          type: 'whiteboard_draw',
          session_id: sessionId,
          elements: novel,
        });
      } else if (call.tool === 'play_prepared_clip') {
        broadcast({
          type: 'video_cue',
          session_id: sessionId,
          pause_sec: call.pause_sec,
          note: call.note,
        });
      } else if (call.tool === 'run_live_example') {
        const execRes = await runSafeCodeSandbox(call.code_snippet);
        codeResult = {
          code: call.code_snippet,
          stdout: execRes.stdout,
          error: execRes.error,
          explanation: call.explanation,
        };
        broadcast({
          type: 'code_output',
          session_id: sessionId,
          code: call.code_snippet,
          stdout: execRes.stdout,
          error: execRes.error,
          explanation: call.explanation,
        });
      } else if (call.tool === 'run_poll') {
        const poll = createPoll(sessionId, call.question, call.options);
        broadcast({ type: 'poll_updated', poll });
      }
    }

    const motion: BotStageMotion = {
      session_id: sessionId,
      zone: stageZone,
      point_element_id: pointElementId,
      gesture,
      emote,
      pedagogical_stage: step.pedagogical_stage,
      wait_time_sec: step.wait_time_sec,
    };
    broadcast({ type: 'bot_stage_update', motion });

    setTimeout(() => emitBotState(subjectBot, 'idle'), 3500);

    const latest = getSessionById(sessionId);
    if (latest) broadcast({ type: 'session_updated', session: latest });

    return {
      step_index: stepIndex,
      title: step.title,
      pedagogical_stage: step.pedagogical_stage,
      syllabus_citation: step.syllabus_citation,
      caption: captionText,
      motion,
      has_audio: Boolean(audioPayload),
      code_result: codeResult,
    };
  }

  app.post('/api/admin/sessions/:sessionId/step', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const sessionId = parseId(req.params.sessionId);
    const stepIndex = Number(req.body?.step_index ?? 0);
    if (!sessionId || !Number.isInteger(stepIndex) || stepIndex < 0) {
      res.status(400).json({ error: 'Valid session ID and step_index required.' });
      return;
    }
    try {
      const result = await executeSessionStep(sessionId, stepIndex, Boolean(req.body?.with_tts ?? true));
      res.json({ session: getSessionById(sessionId), step_result: result });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/admin/sessions/:sessionId/end', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const sessionId = parseId(req.params.sessionId);
    if (!sessionId) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    db.prepare("UPDATE sessions SET status = 'completed' WHERE id = ?").run(sessionId);
    const session = getSessionById(sessionId);
    if (session) {
      recomputeBehaviorPredictions(session.subject_id);
      broadcast({ type: 'session_updated', session });
    }
    res.json({ session });
  });

  // Live Classroom Comprehension Poll Voting
  app.post('/api/classroom/:sessionId/polls/:pollId/vote', (req, res) => {
    const sessionId = parseId(req.params.sessionId);
    const pollId = parseId(req.params.pollId);
    if (!sessionId || !pollId) {
      res.status(400).json({ error: 'Valid sessionId and pollId required.' });
      return;
    }
    try {
      const vote = validatePollVote((req.body ?? {}) as Record<string, unknown>);
      const actor = assertStudentAccess(req, res, vote.student_id);
      if (!actor) return;
      const existing = getPollById(pollId);
      if (!existing || existing.session_id !== sessionId) {
        res.status(404).json({ error: 'Live poll not found for this session.' });
        return;
      }
      const updated = votePoll(pollId, vote.student_id, vote.option_text);
      if (updated) {
        broadcast({ type: 'poll_updated', poll: updated });
        const session = getSessionById(sessionId);
        if (session) {
          recomputeBehaviorPredictions(session.subject_id);
        }
      }
      res.json({ poll: updated });
    } catch (err) {
      handleError(res, err, 400);
    }
  });

  app.post('/api/classroom/run-code', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const code = String(req.body?.code ?? '');
    const sessionId = parseId(req.body?.session_id);
    const result = await runSafeCodeSandbox(code);
    if (sessionId) {
      broadcast({
        type: 'code_output',
        session_id: sessionId,
        code,
        stdout: result.stdout,
        error: result.error,
        explanation: 'Live isolated sandbox execution',
      });
    }
    res.json(result);
  });

  app.post('/api/classroom/tts', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const text = String(req.body?.text ?? '').trim();
    const rawVoice = String(req.body?.voice_name ?? 'Kore') as VoiceName;
    const voiceName: VoiceName = ALLOWED_VOICES.includes(rawVoice) ? rawVoice : 'Kore';
    if (!text) {
      res.status(400).json({ error: 'Text is required for speech synthesis.' });
      return;
    }
    try {
      const audio = await synthesizeFacultySpeech(text, voiceName);
      res.json({ audio_base64: audio.audioBase64, mime_type: audio.mimeType });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/classroom/generate-pptx', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const topic = String(req.body?.topic ?? '').trim();
    const focusPrompt = String(req.body?.focus_prompt ?? '').trim();
    const subjectId = parseId(req.body?.subject_id);
    const unitId = parseId(req.body?.unit_id);
    if (!topic) {
      res.status(400).json({ error: 'Topic is required to build a presentation deck.' });
      return;
    }
    try {
      const subject = subjectId ? getSubjectById(subjectId) : null;
      const unit = unitId ? getUnitById(unitId) : null;
      if (actor.role === 'student' && unit && unit.prep_status !== 'published') {
        res.status(403).json({ error: 'This unit has not been approved for students yet.' });
        return;
      }
      const grounding = await resolveGroundingContext({
        topic,
        subjectId,
        unitId,
        moduleId: null,
      });
      const slides = await generateOnSpotSlidesAgent({
        topic,
        subjectCode: subject?.code,
        subjectName: subject?.name,
        groundingText: grounding.groundingText,
        focusPrompt,
      });
      const pptxBuffer = await buildPptxBuffer(
        subject?.code || 'CLASS',
        subject?.name || 'Schola Autonomy',
        unit?.title || topic,
        slides
      );
      const safeName = `${topic.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 42)}.pptx`;
      recordAudit(actor.role, 'classroom:on_spot_pptx', topic, {
        slides_count: slides.slides.length,
      });
      res.json({
        slides,
        pptx_base64: pptxBuffer.toString('base64'),
        filename: safeName,
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/classroom/generate-video-scene', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const topic = String(req.body?.topic ?? '').trim();
    const focusPrompt = String(req.body?.focus_prompt ?? '').trim();
    const subjectId = parseId(req.body?.subject_id);
    const unitId = parseId(req.body?.unit_id);
    if (!topic) {
      res.status(400).json({ error: 'Topic is required to generate an animated concept scene.' });
      return;
    }
    try {
      const unit = unitId ? getUnitById(unitId) : null;
      if (actor.role === 'student' && unit && unit.prep_status !== 'published') {
        res.status(403).json({ error: 'This unit has not been approved for students yet.' });
        return;
      }
      const grounding = await resolveGroundingContext({
        topic,
        subjectId,
        unitId,
        moduleId: null,
      });
      const scene = await runManimMultiAgentPipeline({
        topic,
        focusConcept: focusPrompt || topic,
        groundingText: grounding.groundingText,
        attemptLocalRender: req.body?.attempt_render !== false,
      });
      recordAudit(actor.role, 'classroom:on_spot_manim_pipeline', topic, {
        elements: scene.elements.length,
        segments: scene.segments?.length ?? 0,
        render_status: scene.render_status ?? 'code_ready_local_preview',
        duration_sec: scene.duration_sec,
      });
      res.json({ scene });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/admin/sessions/:sessionId/checkin-code', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    const sessionId = parseId(req.params.sessionId);
    if (!sessionId) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    const session = getSessionById(sessionId);
    if (!session) {
      res.status(404).json({ error: 'Session not found.' });
      return;
    }
    const issued = issueCheckinCode(sessionId, actor.name, 20);
    recordAudit(actor.role, 'attendance:checkin_pin_issued', String(sessionId), {
      expires_at: issued.expires_at,
    });
    res.json(issued);
  });

  app.post('/api/classroom/:sessionId/checkin-pin', (req, res) => {
    const sessionId = parseId(req.params.sessionId);
    const studentId = parseId(req.body?.student_id);
    const pinCode = String(req.body?.pin_code ?? '').trim();
    if (!sessionId || !studentId || !pinCode) {
      res.status(400).json({ error: 'session_id, student_id, and 6-digit pin_code are required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;
    if (!verifyCheckinCode(sessionId, pinCode)) {
      res.status(403).json({ error: 'Invalid or expired classroom check-in PIN.' });
      return;
    }
    const existing = db
      .prepare('SELECT * FROM attendance WHERE session_id = ? AND student_id = ?')
      .get(sessionId, studentId) as Record<string, unknown> | undefined;
    if (!existing) {
      db.prepare(
        `INSERT INTO attendance (session_id, student_id, check_in_status, midpoint_status, method, confidence, timestamp)
         VALUES (?, ?, 'present', 'verified', 'participation_opt_out', 1.0, datetime('now'))`
      ).run(sessionId, studentId);
    } else {
      db.prepare(
        `UPDATE attendance SET check_in_status = 'present', midpoint_status = 'verified', method = 'participation_opt_out', confidence = 1.0, timestamp = datetime('now')
         WHERE session_id = ? AND student_id = ?`
      ).run(sessionId, studentId);
    }
    const session = getSessionById(sessionId);
    if (session) recomputeBehaviorPredictions(session.subject_id);
    const record = listAttendance(sessionId).find((r) => r.student_id === studentId);
    if (record) broadcast({ type: 'attendance_update', session_id: sessionId, record });
    res.json({ record, verified: true });
  });

  app.post('/api/classroom/transcribe', audioUpload.single('audio'), async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      if (!req.file) {
        res.status(400).json({ error: 'No audio recording provided.' });
        return;
      }
      const transcript = await transcribeStudentAudio(
        req.file.buffer.toString('base64'),
        req.file.mimetype || 'audio/webm'
      );
      res.json({ transcript });
    } catch (err) {
      handleError(res, err);
    }
  });

  // Student Live Doubt (ZERO student PII sent to cloud LLM + citation verified + latency tracked)
  app.post('/api/classroom/:sessionId/doubt', async (req, res) => {
    const sessionId = parseId(req.params.sessionId);
    const studentId = parseId(req.body?.student_id);
    const question = String(req.body?.question ?? '').trim();
    const sourceMode = req.body?.source_mode === 'voice' ? 'voice' : 'text';
    const isLibertyDeepDive = Boolean(req.body?.liberty_deep_dive);

    if (!sessionId || !studentId || !question) {
      res.status(400).json({ error: 'session_id, student_id, and question are required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;

    const session = getSessionById(sessionId);
    if (!session) {
      res.status(404).json({ error: 'Session not found.' });
      return;
    }
    const subject = getSubjectById(session.subject_id);
    const unit = getUnitById(session.unit_id);
    const student = db.prepare('SELECT id, name FROM students WHERE id = ?').get(studentId) as
      | { id: number; name: string }
      | undefined;

    if (!subject || !unit || !student) {
      res.status(404).json({ error: 'Session context or student not found.' });
      return;
    }

    const subjectBot = getPersonaBySubject(subject.id);
    const startedAt = Date.now();

    try {
      emitBotState(subjectBot, 'listening', 'Listening to live student doubt');
      broadcast({
        type: 'bot_stage_update',
        motion: {
          session_id: sessionId,
          zone: 'center_stage',
          point_element_id: null,
          gesture: 'think',
          emote: 'thoughtful',
        },
      });

      const response = await answerLiveDoubtAgent({
        subject,
        unit,
        question,
        isLibertyDeepDive,
      });
      const latencyMs = Date.now() - startedAt;

      db.prepare(
        `INSERT INTO doubts_log (session_id, student_id, question, answer, syllabus_citation, grounded_verified, latency_ms, source_mode)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?)`
      ).run(
        sessionId,
        studentId,
        question,
        response.answer,
        response.syllabus_citation,
        response.grounded_verified ? 1 : 0,
        latencyMs,
        sourceMode
      );

      emitBotState(subjectBot, 'speaking', 'Answering student doubt');
      let audioBase64: string | undefined;
      try {
        const tts = await synthesizeFacultySpeech(response.answer, subject.voice_name);
        audioBase64 = tts.audioBase64;
      } catch {
        // Optional audio fallback
      }

      let stampedElements: WhiteboardPrimitive[] = [];
      if (response.whiteboard_elements?.length > 0) {
        emitBotState(subjectBot, 'drawing', 'Sketching doubt explanation');
        const fresh = getSessionById(sessionId);
        const sanitized = validateWhiteboardBatch(response.whiteboard_elements, 'agent');
        stampedElements = sanitized.map((el, i) => ({
          ...el,
          id: `doubt-${Date.now()}-${i}`,
          author: 'agent',
        }));
        const merged = [...(fresh?.whiteboard ?? []), ...stampedElements];
        db.prepare('UPDATE sessions SET whiteboard_json = ? WHERE id = ?').run(
          JSON.stringify(merged),
          sessionId
        );
        broadcast({
          type: 'whiteboard_draw',
          session_id: sessionId,
          elements: stampedElements,
        });
        broadcast({
          type: 'bot_stage_update',
          motion: {
            session_id: sessionId,
            zone: 'board_right',
            point_element_id: stampedElements[0]?.id ?? null,
            gesture: 'point',
            emote: 'encouraging',
          },
        });
      }

      const doubtEvent = {
        id: crypto.randomUUID(),
        session_id: sessionId,
        student_id: studentId,
        student_name: student.name,
        question,
        answer: response.answer,
        syllabus_citation: response.syllabus_citation,
        grounded_verified: response.grounded_verified,
        source_mode: sourceMode as 'text' | 'voice',
        audio_base64: audioBase64,
        whiteboard_elements: stampedElements,
        timestamp: new Date().toISOString(),
      };

      const speakerName = subjectBot
        ? `${subjectBot.bot_name} (Q&A)`
        : `${subject.code} Faculty Agent (Q&A)`;
      broadcast({ type: 'doubt_answered', session_id: sessionId, doubt: doubtEvent });
      broadcast({
        type: 'caption_update',
        session_id: sessionId,
        speaker: speakerName,
        text: response.answer,
        citation: response.syllabus_citation,
      });

      setTimeout(() => emitBotState(subjectBot, 'idle'), 3000);
      recomputeBehaviorPredictions(subject.id);

      res.json({ doubt: doubtEvent, latency_ms: latencyMs });
    } catch (err) {
      emitBotState(subjectBot, 'idle');
      handleError(res, err);
    }
  });

  // After-Hours DoubtDeskBot TA (Student Portal)
  app.post('/api/student/doubt-desk', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const subjectId = parseId(req.body?.subject_id);
    const question = String(req.body?.question ?? '').trim();
    if (!subjectId || question.length < 3) {
      res.status(400).json({ error: 'Valid subject_id and question are required.' });
      return;
    }
    const subject = getSubjectById(subjectId);
    if (!subject) {
      res.status(404).json({ error: 'Subject not found.' });
      return;
    }
    const doubtDeskBot = getSystemPersona('doubt_desk');
    try {
      emitBotState(doubtDeskBot, 'speaking', `Answering ${subject.code} after-hours question`);
      const reply = await answerDoubtDeskAgent({ subject, question });
      setTimeout(() => emitBotState(doubtDeskBot, 'idle'), 2200);
      res.json({
        bot_name: doubtDeskBot?.bot_name ?? 'DoubtDeskBot',
        subject_code: subject.code,
        ...reply,
      });
    } catch (err) {
      emitBotState(doubtDeskBot, 'idle');
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // PHASE 4: EXAMINATION CELL (CO-PO, MAKER-CHECKER & GRADE APPEALS)
  // ---------------------------------------------------------------------------
  app.post('/api/admin/exams/generate', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty', 'exam_cell']);
    if (!actor) return;

    const examBot = getSystemPersona('exam');
    try {
      const subjectId = parseId(req.body?.subject_id);
      const type = (['assignment', 'quiz', 'exam'].includes(req.body?.type)
        ? req.body.type
        : 'exam') as Assessment['type'];
      const title = String(req.body?.title ?? '').trim();

      if (!subjectId || !title) {
        res.status(400).json({ error: 'Subject and title are required.' });
        return;
      }
      const blueprint = validateExamBlueprint(req.body?.blueprint);
      const subject = getSubjectById(subjectId);
      if (!subject) {
        res.status(404).json({ error: 'Subject not found.' });
        return;
      }

      const selectedUnits = (subject.units ?? []).filter((u) => blueprint.unit_ids.includes(u.id));
      if (selectedUnits.length === 0) {
        res.status(400).json({ error: 'No matching units found for this subject.' });
        return;
      }

      emitBotState(examBot, 'grading', `Authoring CO-PO mapped ${subject.code} ${type}`);
      const generated = await generateAssessmentAgent({
        subject,
        selectedUnits,
        type,
        title,
        blueprint,
      });

      const info = db
        .prepare(
          `INSERT INTO assessments (
             subject_id, type, title, blueprint_json, questions_json, rubric_json, answer_key_json,
             workflow_status, approved_by_admin, published
           ) VALUES (?, ?, ?, ?, ?, ?, ?, 'draft', 0, 0)`
        )
        .run(
          subjectId,
          type,
          title,
          JSON.stringify(blueprint),
          JSON.stringify(generated.questions),
          JSON.stringify(generated.rubric),
          JSON.stringify(generated.answer_key)
        );

      const assessment = getAssessmentById(Number(info.lastInsertRowid));
      emitBotState(examBot, 'celebrating', 'CO–PO paper & rubric drafted');
      setTimeout(() => emitBotState(examBot, 'idle'), 2500);
      if (assessment) {
        recordAudit('exam_bot', 'exam:generated', String(assessment.id), {
          subject_code: subject.code,
          type,
          questions: assessment.questions.length,
        });
      }
      res.status(201).json({ assessment });
    } catch (err) {
      emitBotState(examBot, 'idle');
      handleError(res, err, 400);
    }
  });

  // Maker-Checker Step 1: Faculty Verification of Assessment Paper
  app.post('/api/admin/exams/:assessmentId/faculty-review', (req, res) => {
    const actor = requireRoles(req, res, ['faculty', 'hod', 'exam_cell', 'admin']);
    if (!actor) return;

    const assessmentId = parseId(req.params.assessmentId);
    if (!assessmentId) {
      res.status(400).json({ error: 'Invalid assessment ID.' });
      return;
    }
    db.prepare(
      "UPDATE assessments SET workflow_status = 'faculty_reviewed', faculty_reviewed_by = ? WHERE id = ?"
    ).run(actor.name, assessmentId);
    const assessment = getAssessmentById(assessmentId);
    if (assessment) {
      broadcast({ type: 'assessment_published', assessment });
      recordAudit(actor.role, 'exam:faculty_reviewed', String(assessmentId), {
        reviewer: actor.name,
        title: assessment.title,
      });
    }
    res.json({ assessment });
  });

  // Maker-Checker Step 2: Exam Cell / HOD Approval & Publish
  app.post('/api/admin/exams/:assessmentId/approve', (req, res) => {
    const actor = requireRoles(req, res, ['exam_cell', 'hod', 'admin']);
    if (!actor) return;

    const assessmentId = parseId(req.params.assessmentId);
    if (!assessmentId) {
      res.status(400).json({ error: 'Invalid assessment ID.' });
      return;
    }
    db.prepare(
      "UPDATE assessments SET workflow_status = 'approved', approved_by_admin = 1, published = 1 WHERE id = ?"
    ).run(assessmentId);
    const assessment = getAssessmentById(assessmentId);
    if (assessment) {
      broadcast({ type: 'assessment_published', assessment });
      recordAudit(actor.role, 'exam:approved', String(assessmentId), {
        approver: actor.name,
        title: assessment.title,
        subject_code: assessment.subject_code,
      });
    }
    res.json({ assessment });
  });

  // Student submission (ExamBot grades anonymized answers; ALWAYS awaits human Exam Cell release)
  app.post('/api/student/submissions', async (req, res) => {
    const examBot = getSystemPersona('exam');
    try {
      const assessmentId = parseId(req.body?.assessment_id);
      const studentId = parseId(req.body?.student_id);
      const answers = req.body?.answers as Array<{ question_id: string; answer_text: string }>;

      if (!assessmentId || !studentId || !Array.isArray(answers) || answers.length === 0) {
        res.status(400).json({ error: 'assessment_id, student_id, and answers are required.' });
        return;
      }
      const actor = assertStudentAccess(req, res, studentId);
      if (!actor) return;

      const assessment = getAssessmentById(assessmentId);
      if (!assessment) {
        res.status(404).json({ error: 'Assessment not found.' });
        return;
      }
      if (actor.role === 'student' && !assessment.published) {
        res.status(403).json({ error: 'Assessment has not been published yet.' });
        return;
      }

      emitBotState(examBot, 'grading', `Rubric-scoring ${assessment.title}`);
      const graded = await gradeSubmissionAgent({ assessment, answers });
      const needsReview = graded.confidence < 0.78 ? 1 : 0;

      // Maker-checker policy: admin_approved starts at 0 until human Exam Cell releases marks
      const info = db
        .prepare(
          `INSERT INTO submissions (
            assessment_id, student_id, answers_json, score, max_score, confidence,
            feedback_json, faculty_reviewed, needs_admin_review, admin_approved
          ) VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?, 0)`
        )
        .run(
          assessmentId,
          studentId,
          JSON.stringify(answers),
          graded.score,
          graded.max_score,
          graded.confidence,
          JSON.stringify({
            summary: graded.summary,
            strengths: graded.strengths,
            improvements: graded.improvements,
            criteria: graded.criteria,
          }),
          needsReview
        );

      recomputeBehaviorPredictions(assessment.subject_id);

      const allSubs = listSubmissions();
      const created = allSubs.find((s) => s.id === Number(info.lastInsertRowid));
      if (created) {
        broadcast({ type: 'submission_graded', submission: created });
        recordAudit('exam_bot', 'submission:draft_graded', String(created.id), {
          assessment_id: assessmentId,
          confidence: created.confidence,
          awaiting_exam_cell: true,
        });
      }
      emitBotState(examBot, 'celebrating', 'Draft rubric score queued for Exam Cell');
      setTimeout(() => emitBotState(examBot, 'idle'), 2500);
      res.status(201).json({ submission: created });
    } catch (err) {
      emitBotState(examBot, 'idle');
      handleError(res, err);
    }
  });

  app.post('/api/admin/submissions/:submissionId/faculty-review', (req, res) => {
    const actor = requireRoles(req, res, ['faculty', 'exam_cell', 'hod', 'admin']);
    if (!actor) return;

    const submissionId = parseId(req.params.submissionId);
    if (!submissionId) {
      res.status(400).json({ error: 'Invalid submission ID.' });
      return;
    }
    db.prepare('UPDATE submissions SET faculty_reviewed = 1 WHERE id = ?').run(submissionId);
    const updated = listSubmissions().find((s) => s.id === submissionId);
    if (updated) {
      broadcast({ type: 'submission_graded', submission: updated });
      recordAudit(actor.role, 'submission:faculty_verified', String(submissionId), {
        reviewer: actor.name,
      });
    }
    res.json({ submission: updated });
  });

  app.post('/api/admin/submissions/:submissionId/approve', (req, res) => {
    const actor = requireRoles(req, res, ['exam_cell', 'hod', 'admin']);
    if (!actor) return;

    const submissionId = parseId(req.params.submissionId);
    if (!submissionId) {
      res.status(400).json({ error: 'Invalid submission ID.' });
      return;
    }
    const overrideScore =
      req.body?.score !== undefined && req.body?.score !== null ? Number(req.body.score) : null;

    if (overrideScore !== null && !Number.isNaN(overrideScore)) {
      db.prepare(
        'UPDATE submissions SET score = ?, faculty_reviewed = 1, admin_approved = 1, needs_admin_review = 0 WHERE id = ?'
      ).run(Math.max(0, overrideScore), submissionId);
    } else {
      db.prepare(
        'UPDATE submissions SET faculty_reviewed = 1, admin_approved = 1, needs_admin_review = 0 WHERE id = ?'
      ).run(submissionId);
    }

    const updated = listSubmissions().find((s) => s.id === submissionId);
    if (updated) {
      broadcast({ type: 'submission_graded', submission: updated });
      recordAudit(actor.role, 'submission:approved_released', String(submissionId), {
        approver: actor.name,
        final_score: `${updated.score}/${updated.max_score}`,
      });
    }
    res.json({ submission: updated });
  });

  // Grade Appeals & Human Revaluation Queue
  app.post('/api/student/appeals', (req, res) => {
    try {
      const input = validateAppealInput((req.body ?? {}) as Record<string, unknown>);
      const actor = assertStudentAccess(req, res, input.student_id);
      if (!actor) return;
      const sub = listSubmissions().find((s) => s.id === input.submission_id);
      if (!sub || sub.student_id !== input.student_id) {
        res.status(404).json({ error: 'Matching student submission not found.' });
        return;
      }
      if (!sub.admin_approved) {
        res.status(400).json({
          error: 'You can file a revaluation appeal once Exam Cell releases the final grade.',
        });
        return;
      }

      const appeal = createAppeal({
        submission_id: input.submission_id,
        student_id: input.student_id,
        original_score: sub.score,
        reason: input.reason,
      });
      broadcast({ type: 'appeal_updated', appeal });
      recordAudit('student', 'appeal:submitted', String(appeal.id), {
        submission_id: input.submission_id,
        original_score: sub.score,
      });
      res.status(201).json({ appeal });
    } catch (err) {
      handleError(res, err, 400);
    }
  });

  app.patch('/api/admin/appeals/:appealId', (req, res) => {
    const actor = requireRoles(req, res, ['faculty', 'exam_cell', 'hod', 'admin']);
    if (!actor) return;

    const appealId = parseId(req.params.appealId);
    if (!appealId) {
      res.status(400).json({ error: 'Invalid appeal ID.' });
      return;
    }
    const status = req.body?.status === 'revised' ? 'revised' : 'upheld';
    const revisedScore =
      status === 'revised' && req.body?.revised_score !== undefined
        ? Math.max(0, Number(req.body.revised_score))
        : null;
    const resolutionNote =
      String(req.body?.resolution_note ?? '').trim().slice(0, 400) ||
      (status === 'revised'
        ? 'Marks revised after human rubric verification.'
        : 'Original rubric evaluation upheld after review.');

    const updated = resolveAppeal({
      appeal_id: appealId,
      status,
      revised_score: revisedScore,
      resolution_note: resolutionNote,
      resolved_by: actor.name,
    });
    if (!updated) {
      res.status(404).json({ error: 'Appeal not found.' });
      return;
    }

    broadcast({ type: 'appeal_updated', appeal: updated });
    const sub = listSubmissions().find((s) => s.id === updated.submission_id);
    if (sub) {
      broadcast({ type: 'submission_graded', submission: sub });
      const assess = getAssessmentById(sub.assessment_id);
      if (assess) recomputeBehaviorPredictions(assess.subject_id);
    }
    recordAudit(actor.role, `appeal:${status}`, String(appealId), {
      resolved_by: actor.name,
      revised_score: revisedScore,
    });
    res.json({ appeal: updated });
  });

  // ---------------------------------------------------------------------------
  // PHASE 5: BIOMETRIC PRIVACY, OPT-OUT, ATTENDANCE & ETHICAL PREDICTOR
  // ---------------------------------------------------------------------------
  app.post('/api/students', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    const rollNo = String(req.body?.roll_no ?? '').trim().toUpperCase();
    const name = String(req.body?.name ?? '').trim();
    const email = String(req.body?.email ?? '').trim();
    if (!rollNo || !name) {
      res.status(400).json({ error: 'Roll number and full name are required.' });
      return;
    }
    try {
      db.prepare(
        'INSERT INTO students (roll_no, name, email, liberty_tier) VALUES (?, ?, ?, ?)'
      ).run(rollNo, name, email || `${rollNo.toLowerCase()}@schola.edu`, 'standard');
      recordAudit(actor.role, 'student:registered', rollNo, { name });
      res.status(201).json({ students: listStudents() });
    } catch (err) {
      handleError(res, err, 409);
    }
  });

  // Explicit biometric consent & non-camera opt-out toggle
  app.post('/api/vision/consent', (req, res) => {
    const studentId = parseId(req.body?.student_id);
    if (!studentId) {
      res.status(400).json({ error: 'Valid student_id is required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;
    const biometricConsent = Boolean(req.body?.biometric_consent);
    const visionOptOut = Boolean(req.body?.vision_opt_out);

    db.prepare(
      'UPDATE students SET biometric_consent = ?, vision_opt_out = ? WHERE id = ?'
    ).run(biometricConsent && !visionOptOut ? 1 : 0, visionOptOut ? 1 : 0, studentId);

    recordAudit('student', 'privacy:vision_preferences_updated', String(studentId), {
      biometric_consent: biometricConsent && !visionOptOut,
      vision_opt_out: visionOptOut,
    });
    res.json({ students: listStudents() });
  });

  // Store AES-256-GCM encrypted compact face vector (requires consent)
  app.post('/api/vision/enroll', (req, res) => {
    const studentId = parseId(req.body?.student_id);
    const descriptor = req.body?.descriptor as number[];
    const explicitConsent = Boolean(req.body?.consent);

    if (!studentId || !Array.isArray(descriptor) || descriptor.length < 16) {
      res
        .status(400)
        .json({ error: 'Valid student_id and compact numeric face descriptor required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;
    const row = db
      .prepare('SELECT biometric_consent FROM students WHERE id = ?')
      .get(studentId) as { biometric_consent: number } | undefined;
    if (!row) {
      res.status(404).json({ error: 'Student not found.' });
      return;
    }
    if (!explicitConsent && !row.biometric_consent) {
      res.status(403).json({
        error: 'Explicit biometric consent is required before enrolling a local face descriptor.',
      });
      return;
    }

    const cleanVec = descriptor.slice(0, 128).map((v) => Number(v) || 0);
    saveStudentFaceDescriptor(studentId, cleanVec);
    recordAudit('student', 'privacy:biometric_enrolled_encrypted', String(studentId), {
      encryption: 'aes-256-gcm',
      dimensions: cleanVec.length,
    });
    res.json({ enrolled: true, encrypted: true, students: listStudents() });
  });

  // Right-to-delete: wipe encrypted face descriptor immediately
  app.delete('/api/vision/biometrics/:studentId', (req, res) => {
    const studentId = parseId(req.params.studentId);
    if (!studentId) {
      res.status(400).json({ error: 'Invalid student ID.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;
    deleteStudentFaceDescriptor(studentId);
    recordAudit('student', 'privacy:biometric_data_deleted', String(studentId), {
      wiped_at: new Date().toISOString(),
    });
    res.json({ deleted: true, students: listStudents() });
  });

  // Supports both local-vision check-in (with real similarity threshold) and equal-weight non-camera participation opt-out
  app.post('/api/vision/attendance', (req, res) => {
    const sessionId = parseId(req.body?.session_id);
    const studentId = parseId(req.body?.student_id);
    const phase = req.body?.phase === 'midpoint' ? 'midpoint' : 'check_in';
    const method =
      req.body?.method === 'participation_opt_out' ? 'participation_opt_out' : 'local_vision';
    const probeDescriptor = req.body?.descriptor as number[] | undefined;

    if (!sessionId || !studentId) {
      res.status(400).json({ error: 'session_id and student_id are required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;

    let similarity = method === 'participation_opt_out' ? 1.0 : 0;
    if (method === 'local_vision') {
      const enrolled = getStudentFaceDescriptor(studentId);
      if (
        enrolled.length === 0 ||
        !Array.isArray(probeDescriptor) ||
        probeDescriptor.length !== enrolled.length
      ) {
        res.status(400).json({
          error:
            'Enroll a local descriptor with consent first, or use the Classroom PIN / Non-Camera Participation Check-In.',
        });
        return;
      }
      similarity = Math.max(0, Math.min(1, Number(cosineSimilarityVec(enrolled, probeDescriptor).toFixed(2))));
      if (similarity < 0.78) {
        res.status(403).json({
          error: `Local descriptor similarity (${similarity}) is below the 0.78 verification threshold. Try again in better lighting or use Classroom PIN check-in.`,
          similarity,
        });
        return;
      }
    }

    const existing = db
      .prepare('SELECT * FROM attendance WHERE session_id = ? AND student_id = ?')
      .get(sessionId, studentId) as Record<string, unknown> | undefined;

    if (!existing) {
      db.prepare(
        `INSERT INTO attendance (session_id, student_id, check_in_status, midpoint_status, method, confidence, timestamp)
         VALUES (?, ?, 'present', ?, ?, ?, datetime('now'))`
      ).run(sessionId, studentId, phase === 'midpoint' ? 'verified' : 'pending', method, similarity);
    } else if (phase === 'midpoint') {
      db.prepare(
        `UPDATE attendance SET midpoint_status = 'verified', method = ?, confidence = ?, timestamp = datetime('now')
         WHERE session_id = ? AND student_id = ?`
      ).run(method, similarity, sessionId, studentId);
    } else {
      db.prepare(
        `UPDATE attendance SET check_in_status = 'present', method = ?, confidence = ?, timestamp = datetime('now')
         WHERE session_id = ? AND student_id = ?`
      ).run(method, similarity, sessionId, studentId);
    }

    const session = getSessionById(sessionId);
    if (session) recomputeBehaviorPredictions(session.subject_id);

    const watchBot = getSystemPersona('watch');
    emitBotState(
      watchBot,
      'listening',
      method === 'participation_opt_out'
        ? 'Logged non-camera participation check-in'
        : 'Logged encrypted local vision check-in'
    );
    setTimeout(() => emitBotState(watchBot, 'idle'), 2000);

    const record = listAttendance(sessionId).find((r) => r.student_id === studentId);
    if (record) {
      broadcast({ type: 'attendance_update', session_id: sessionId, record });
    }
    res.json({ record, similarity, method });
  });

  // Class-level pacing signal ONLY (never used for individual marks or Liberty Mode!)
  app.post('/api/vision/engagement', (req, res) => {
    const sessionId = parseId(req.body?.session_id);
    const studentId = parseId(req.body?.student_id);
    const attentionScore = Math.max(0, Math.min(100, Number(req.body?.attention_score ?? 0)));
    const gazeState = ['focused', 'looking_away', 'taking_notes', 'away'].includes(
      req.body?.gaze_state
    )
      ? req.body.gaze_state
      : 'focused';
    const postureFlag = ['upright', 'leaning', 'low_visibility'].includes(req.body?.posture_flag)
      ? req.body.posture_flag
      : 'upright';

    if (!sessionId || !studentId) {
      res.status(400).json({ error: 'session_id and student_id are required.' });
      return;
    }
    const actor = assertStudentAccess(req, res, studentId);
    if (!actor) return;

    const info = db
      .prepare(
        `INSERT INTO engagement_logs (session_id, student_id, attention_score, gaze_state, posture_flag)
         VALUES (?, ?, ?, ?, ?)`
      )
      .run(sessionId, studentId, attentionScore, gazeState, postureFlag);

    const latest = listEngagementLogs(sessionId).find((e) => e.id === Number(info.lastInsertRowid));
    if (latest) {
      broadcast({ type: 'engagement_tick', session_id: sessionId, log: latest });
    }

    const watchBot = getSystemPersona('watch');
    emitBotState(watchBot, 'listening', 'Updated anonymized class pacing signal');
    setTimeout(() => emitBotState(watchBot, 'idle'), 1500);

    // Check CLASS-LEVEL rolling aggregate (never individual punishment) for supportive recap
    const session = getSessionById(sessionId);
    if (session) {
      const classAvgRow = db
        .prepare(
          `SELECT AVG(attention_score) as avg_s FROM (
            SELECT attention_score FROM engagement_logs WHERE session_id = ? ORDER BY id DESC LIMIT 6
          )`
        )
        .get(sessionId) as { avg_s: number | null };

      if (classAvgRow.avg_s !== null && Number(classAvgRow.avg_s) < 55) {
        const now = Date.now();
        const prev = lastRecapBySession.get(sessionId) ?? 0;
        if (now - prev > 45000) {
          lastRecapBySession.set(sessionId, now);
          const subjectBot = getPersonaBySubject(session.subject_id);
          emitBotState(subjectBot, 'speaking', 'Offering class-wide recap pause');
          broadcast({
            type: 'caption_update',
            session_id: sessionId,
            speaker: subjectBot
              ? `${subjectBot.bot_name} (Class Pacing Recap)`
              : `${session.subject_code} Recap`,
            text: `Quick class-wide pause on ${session.unit_title || session.title}: let us review the current diagram slowly — vote in the poll or ask a doubt anytime.`,
          });
          setTimeout(() => emitBotState(subjectBot, 'idle'), 2800);
        }
      }
    }

    res.json({ log: latest, aggregate_only: true });
  });

  app.post('/api/admin/predictions/recompute', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    const subjectId = req.body?.subject_id ? parseId(req.body.subject_id) ?? undefined : undefined;
    const mentorBot = getSystemPersona('mentor');
    emitBotState(mentorBot, 'grading', 'Updating ethical academic forecasts');
    const predictions = recomputeBehaviorPredictions(subjectId);
    setTimeout(() => emitBotState(mentorBot, 'idle'), 1600);
    res.json({ predictions });
  });

  // ---------------------------------------------------------------------------
  // V4 MULTI-STEP TEACHING PIPELINE, DIAGNOSTIC, SSE STREAMING & RAISE HAND
  // ---------------------------------------------------------------------------
  app.post('/api/pipeline/diagnostic', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const topic = String(req.body?.topic ?? '').trim();
      const learnerMode = req.body?.learner_mode === 'faculty' ? 'faculty' : 'student';
      const facultyTrack =
        req.body?.faculty_track === 'teaching_methods'
          ? 'teaching_methods'
          : req.body?.faculty_track === 'subject_upskilling'
            ? 'subject_upskilling'
            : null;
      const subjectId = req.body?.subject_id ? parseId(req.body.subject_id) : null;
      const unitId = req.body?.unit_id ? parseId(req.body.unit_id) : null;
      const moduleId = req.body?.module_id ? String(req.body.module_id).trim() : null;

      if (!topic || topic.length < 2) {
        res.status(400).json({ error: 'A valid topic is required to generate an entry diagnostic.' });
        return;
      }

      const grounding = await resolveGroundingContext({
        topic,
        subjectId,
        unitId,
        moduleId,
      });

      const questions = await generateDiagnosticQuestions({
        topic,
        learnerMode,
        facultyTrack,
        groundingText: grounding.groundingText,
      });

      const diagnostic = createDiagnosticAttempt({
        topic,
        subject_id: grounding.subject?.id ?? subjectId,
        unit_id: grounding.unit?.id ?? unitId,
        learner_mode: learnerMode,
        faculty_track: facultyTrack,
        questions,
      });

      res.status(201).json({ diagnostic, grounding_sources: grounding.groundingSources });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/pipeline/diagnostic/submit', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const attemptId = parseId(req.body?.attempt_id);
      const answers = Array.isArray(req.body?.answers)
        ? req.body.answers.map((n: unknown) => Number(n))
        : null;

      if (!attemptId || !answers) {
        res.status(400).json({ error: 'attempt_id and answers array are required.' });
        return;
      }

      const attempt = getDiagnosticAttemptById(attemptId);
      if (!attempt) {
        res.status(404).json({ error: 'Diagnostic attempt not found.' });
        return;
      }

      const result = scoreDiagnosticAnswers({
        attemptId: attempt.id,
        questions: attempt.questions,
        answers,
        learnerMode: attempt.learner_mode,
      });

      completeDiagnosticAttempt({
        id: attempt.id,
        answers,
        score: result.score,
        depth_level: result.depth_level,
      });

      res.json({ result });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/pipeline/plan', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const topic = String(req.body?.topic ?? '').trim();
      const learnerMode = req.body?.learner_mode === 'faculty' ? 'faculty' : 'student';
      const facultyTrack =
        req.body?.faculty_track === 'teaching_methods'
          ? 'teaching_methods'
          : req.body?.faculty_track === 'subject_upskilling'
            ? 'subject_upskilling'
            : null;
      const depthLevel =
        req.body?.depth_level === 'advanced'
          ? 'advanced'
          : req.body?.depth_level === 'intermediate'
            ? 'intermediate'
            : 'beginner';
      const sessionId = req.body?.session_id ? parseId(req.body.session_id) : null;
      const subjectId = req.body?.subject_id ? parseId(req.body.subject_id) : null;
      const unitId = req.body?.unit_id ? parseId(req.body.unit_id) : null;
      const moduleId = req.body?.module_id ? String(req.body.module_id).trim() : null;

      if (!topic || topic.length < 2) {
        res.status(400).json({ error: 'A topic is required to build the multi-step lesson pipeline.' });
        return;
      }

      const grounding = await resolveGroundingContext({
        topic,
        subjectId,
        unitId,
        moduleId,
      });

      const { personaName, personaPrompt } = buildLearnerPersona({
        learnerMode,
        facultyTrack,
        depthLevel,
        subject: grounding.subject,
      });

      // Stage 1–3: Topic -> Prerequisite Map -> Learning Objectives -> 6–10 Segment Outline
      const planned = await planLessonPipelineWithGemini({
        topic,
        depthLevel,
        learnerMode,
        facultyTrack,
        personaPrompt,
        groundingText: grounding.groundingText,
      });

      let pipeline = createLessonPipeline({
        session_id: sessionId,
        subject_id: grounding.subject?.id ?? subjectId,
        unit_id: grounding.unit?.id ?? unitId,
        module_id: moduleId,
        topic,
        learner_mode: learnerMode,
        faculty_track: facultyTrack,
        depth_level: depthLevel,
        persona_name: personaName,
        persona_prompt: personaPrompt,
        prerequisite_map: planned.prerequisite_map,
        learning_objectives: planned.learning_objectives,
        segment_outline: planned.segment_outline,
        segments: [],
        grounding_sources: grounding.groundingSources,
      });

      // Immediately generate & verify Segment 0 so the classroom can start right away
      const seg0 = await generateAndVerifySegmentWithGemini({
        pipeline,
        segmentIndex: 0,
        groundingText: grounding.groundingText,
      });

      pipeline = saveLessonPipelineSegments(pipeline.id, [seg0]) ?? pipeline;

      if (sessionId && seg0.whiteboard_elements.length > 0) {
        db.prepare('UPDATE sessions SET whiteboard_json = ? WHERE id = ?').run(
          JSON.stringify(seg0.whiteboard_elements),
          sessionId
        );
        broadcast({
          type: 'whiteboard_draw',
          session_id: sessionId,
          elements: seg0.whiteboard_elements,
          replace: true,
        });
      }

      res.status(201).json({ pipeline });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.get('/api/pipeline/by-session/:sessionId', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const sessionId = parseId(req.params.sessionId);
    if (!sessionId) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    const pipeline = getLatestLessonPipelineBySession(sessionId);
    res.json({ pipeline });
  });

  app.get('/api/pipeline/:pipelineId', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const pipelineId = parseId(req.params.pipelineId);
    if (!pipelineId) {
      res.status(400).json({ error: 'Invalid pipeline ID.' });
      return;
    }
    const pipeline = getLessonPipelineById(pipelineId);
    if (!pipeline) {
      res.status(404).json({ error: 'Lesson pipeline not found.' });
      return;
    }
    res.json({ pipeline });
  });

  // Cumulative segment generator & verifier (also powers background lookahead of Segment N+1)
  app.post('/api/pipeline/:pipelineId/segment/:index', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const pipelineId = parseId(req.params.pipelineId);
      const segIdx = Number(req.params.index);
      const force = req.query.force === '1' || req.body?.force === true;

      if (!pipelineId || !Number.isInteger(segIdx) || segIdx < 0) {
        res.status(400).json({ error: 'Valid pipelineId and segment index are required.' });
        return;
      }

      const pipeline = getLessonPipelineById(pipelineId);
      if (!pipeline) {
        res.status(404).json({ error: 'Lesson pipeline not found.' });
        return;
      }

      if (segIdx >= pipeline.total_planned_segments) {
        res.status(400).json({ error: 'Segment index exceeds planned segment count.' });
        return;
      }

      const existing = pipeline.segments.find((s) => s.segment_index === segIdx);
      if (existing && !force) {
        res.json({ segment: existing, pipeline, cached: true });
        return;
      }

      const grounding = await resolveGroundingContext({
        topic: pipeline.topic,
        subjectId: pipeline.subject_id,
        unitId: pipeline.unit_id,
        moduleId: pipeline.module_id,
      });

      const generated = await generateAndVerifySegmentWithGemini({
        pipeline,
        segmentIndex: segIdx,
        groundingText: grounding.groundingText,
      });

      const merged = [
        ...pipeline.segments.filter((s) => s.segment_index !== segIdx),
        generated,
      ];
      const updated = saveLessonPipelineSegments(pipeline.id, merged) ?? pipeline;

      res.json({ segment: generated, pipeline: updated, cached: false });
    } catch (err) {
      handleError(res, err);
    }
  });

  // Zero-stall SSE sentence streaming for live voice narration & "Explain Simpler"
  app.get('/api/pipeline/:pipelineId/segment/:index/stream', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const pipelineId = parseId(req.params.pipelineId);
    const segIdx = Number(req.params.index);
    const simplerMode = req.query.simpler === '1' || req.query.simpler === 'true';

    if (!pipelineId || !Number.isInteger(segIdx) || segIdx < 0) {
      res.status(400).json({ error: 'Valid pipelineId and segment index are required.' });
      return;
    }

    const pipeline = getLessonPipelineById(pipelineId);
    if (!pipeline) {
      res.status(404).json({ error: 'Lesson pipeline not found.' });
      return;
    }

    const segment = pipeline.segments.find((s) => s.segment_index === segIdx);
    if (!segment) {
      res.status(404).json({ error: 'Requested segment has not been generated yet.' });
      return;
    }

    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders?.();

    let closed = false;
    req.on('close', () => {
      closed = true;
    });

    const sendEvent = (event: string, data: unknown) => {
      if (closed) return;
      res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
    };

    try {
      const grounding = await resolveGroundingContext({
        topic: pipeline.topic,
        subjectId: pipeline.subject_id,
        unitId: pipeline.unit_id,
        moduleId: pipeline.module_id,
      });

      sendEvent('start', {
        pipeline_id: pipeline.id,
        segment_index: segIdx,
        simpler: simplerMode,
        citation: segment.syllabus_citation,
      });

      const collected: string[] = [];
      for await (const sentence of streamSegmentNarrationSentences({
        pipeline,
        segment,
        simplerMode,
        groundingText: grounding.groundingText,
      })) {
        if (closed) break;
        collected.push(sentence.text);
        sendEvent('sentence', sentence);
      }

      const fullText = collected.join(' ');
      if (simplerMode && fullText.length > 0) {
        const updatedSegments = pipeline.segments.map((s) =>
          s.segment_index === segIdx ? { ...s, simpler_explanation: fullText } : s
        );
        saveLessonPipelineSegments(pipeline.id, updatedSegments);
      }

      sendEvent('done', {
        pipeline_id: pipeline.id,
        segment_index: segIdx,
        simpler: simplerMode,
        sentence_count: collected.length,
        full_text: fullText,
      });
      res.end();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Streaming narration failed.';
      sendEvent('error', { error: msg });
      res.end();
    }
  });

  // Raise Hand pause/interrupt anchored strictly to the active segment
  app.post('/api/pipeline/:pipelineId/interrupt', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const pipelineId = parseId(req.params.pipelineId);
      const segmentIndex = Number(req.body?.segment_index ?? 0);
      const question = String(req.body?.question ?? '').trim();

      if (!pipelineId || !question || question.length < 2) {
        res.status(400).json({ error: 'Valid pipelineId and question are required.' });
        return;
      }

      const pipeline = getLessonPipelineById(pipelineId);
      if (!pipeline) {
        res.status(404).json({ error: 'Lesson pipeline not found.' });
        return;
      }

      const segment =
        pipeline.segments.find((s) => s.segment_index === segmentIndex) ?? pipeline.segments[0];
      if (!segment) {
        res.status(404).json({ error: 'No active lesson segment available to answer from.' });
        return;
      }

      const grounding = await resolveGroundingContext({
        topic: pipeline.topic,
        subjectId: pipeline.subject_id,
        unitId: pipeline.unit_id,
        moduleId: pipeline.module_id,
      });

      const resolved = await answerPipelineInterruptWithGemini({
        pipeline,
        segment,
        question,
        groundingText: grounding.groundingText,
      });

      if (pipeline.session_id && resolved.whiteboard_elements.length > 0) {
        broadcast({
          type: 'whiteboard_draw',
          session_id: pipeline.session_id,
          elements: resolved.whiteboard_elements,
        });
      }

      res.json(resolved);
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // STRICT SCHEMA-VALIDATED JSON LECTURE SCRIPT ENGINE (8-12 STEPS, 7 ACTIONS)
  // ---------------------------------------------------------------------------
  app.post('/api/lecture/generate', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const topic = String(req.body?.topic ?? '').trim();
      const learnerMode = req.body?.learner_mode === 'faculty' ? 'faculty' : 'student';
      const facultyTrack =
        req.body?.faculty_track === 'teaching_methods'
          ? 'teaching_methods'
          : req.body?.faculty_track === 'subject_upskilling'
            ? 'subject_upskilling'
            : null;
      const depthLevel =
        req.body?.depth_level === 'advanced'
          ? 'advanced'
          : req.body?.depth_level === 'intermediate'
            ? 'intermediate'
            : 'beginner';
      const sessionId = parseId(req.body?.session_id);
      const subjectId = parseId(req.body?.subject_id);
      const unitId = parseId(req.body?.unit_id);
      const moduleId = req.body?.module_id ? String(req.body.module_id).trim() : null;

      if (actor.role === 'student' && unitId) {
        const unitCheck = getUnitById(unitId);
        if (unitCheck && unitCheck.prep_status !== 'published') {
          res.status(403).json({
            error: 'This unit is awaiting Faculty review and HOD approval before students can access it.',
          });
          return;
        }
      }

      if (!topic && !unitId && !moduleId) {
        res.status(400).json({ error: 'Provide a topic, unit_id, or module_id.' });
        return;
      }

      const grounding = await resolveGroundingContext({
        topic: topic || 'University Lecture',
        subjectId,
        unitId,
        moduleId,
      });
      const resolvedTopic = topic || grounding.unit?.title || 'University Lecture';
      const persona = buildLearnerPersona({
        learnerMode,
        facultyTrack,
        depthLevel,
        subject: grounding.subject,
      });

      const resolvedStudentId =
        actor.role === 'student' ? actor.student_id : parseId(req.body?.student_id);
      const studentRow = resolvedStudentId ? getStudentById(resolvedStudentId) : null;
      const rapport = resolvedStudentId
        ? getStudentRapport(resolvedStudentId, grounding.subject?.id ?? subjectId)
        : null;

      const generated = await generateValidatedLectureScript({
        topic: resolvedTopic,
        learnerMode,
        facultyTrack,
        depthLevel,
        personaName: persona.personaName,
        personaPrompt: persona.personaPrompt,
        groundingText: grounding.groundingText,
        studentRapport:
          learnerMode === 'student'
            ? {
                studentName: studentRow?.name ?? actor.name,
                strengths: rapport?.strengths,
                struggles: rapport?.struggles,
                lastQuestion: rapport?.last_question,
                preferredPace: rapport?.preferred_pace,
              }
            : null,
      });

      const lecture = createStructuredLectureScript({
        session_id: sessionId,
        subject_id: grounding.subject?.id ?? subjectId,
        unit_id: grounding.unit?.id ?? unitId,
        module_id: moduleId,
        student_id: resolvedStudentId ?? null,
        topic: resolvedTopic,
        learner_mode: learnerMode,
        faculty_track: facultyTrack,
        depth_level: depthLevel,
        persona_name: persona.personaName,
        validation_attempts: generated.validationAttempts,
        schema_valid: generated.schemaValid,
        steps: generated.steps,
        grounding_sources: grounding.groundingSources,
      });

      if (resolvedStudentId) {
        upsertStudentRapport({
          student_id: resolvedStudentId,
          subject_id: grounding.subject?.id ?? subjectId ?? null,
          last_topic: resolvedTopic,
        });
      }

      recordAudit(actor.role, 'lecture_script:generated', String(lecture.id), {
        topic: lecture.topic,
        depth_level: lecture.depth_level,
        steps: lecture.steps.length,
        validation_attempts: lecture.validation_attempts,
      });

      res.status(201).json({ lecture });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.get('/api/lecture/by-session/:sessionId', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const sessionId = parseId(req.params.sessionId);
    if (!sessionId) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    res.json({ lecture: getLatestStructuredLectureBySession(sessionId) });
  });

  app.get('/api/lecture/by-module/:moduleId', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const moduleId = String(req.params.moduleId ?? '').trim();
    if (!moduleId) {
      res.status(400).json({ error: 'Invalid module ID.' });
      return;
    }
    res.json({ lecture: getLatestStructuredLectureByModule(moduleId) });
  });

  app.get('/api/lecture/by-topic', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const studentId = actor.student_id ?? parseId(req.query.student_id);
    if (!studentId) {
      res.json({ lecture: null });
      return;
    }
    const topic = typeof req.query.topic === 'string' ? req.query.topic.trim() : null;
    res.json({ lecture: getLatestStructuredLectureByStudent(studentId, topic || null) });
  });

  app.get('/api/student/rapport', (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    const studentId =
      actor.role === 'student' ? actor.student_id : parseId(req.query.student_id);
    if (!studentId) {
      res.json({ rapport: null });
      return;
    }
    const subjectId = req.query.subject_id ? parseId(req.query.subject_id) : null;
    res.json({ rapport: getStudentRapport(studentId, subjectId) });
  });

  app.post('/api/lecture/:lectureId/answer', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const lectureId = parseId(req.params.lectureId);
      const stepIndex = Number(req.body?.step_index);
      const answer = req.body?.answer;
      if (!lectureId || !Number.isInteger(stepIndex)) {
        res.status(400).json({ error: 'Invalid lecture ID or step_index.' });
        return;
      }

      const lecture = getStructuredLectureScriptById(lectureId);
      if (!lecture) {
        res.status(404).json({ error: 'Lecture script not found.' });
        return;
      }
      const step = lecture.steps[stepIndex];
      if (!step || step.step_type !== 'check_question' || !step.check_question) {
        res.status(400).json({ error: 'Selected step is not a check_question.' });
        return;
      }

      const evaluation = await evaluateCheckAnswer({
        question: step.check_question,
        studentAnswer: answer,
      });

      let alternative = null;
      if (!evaluation.correct) {
        const grounding = await resolveGroundingContext({
          topic: lecture.topic,
          subjectId: lecture.subject_id,
          unitId: lecture.unit_id,
          moduleId: lecture.module_id,
        });
        const prevConceptStep =
          lecture.steps
            .slice(0, stepIndex)
            .reverse()
            .find((s) => s.step_type.startsWith('concept_')) ?? step;

        const wrongAnswerText =
          step.check_question.format === 'mcq' && step.check_question.options
            ? step.check_question.options[Number(answer)] ?? String(answer)
            : String(answer ?? '');

        alternative = await generateAlternativeExplanation({
          topic: lecture.topic,
          stepTitle: prevConceptStep.title,
          originalSpeech: prevConceptStep.speech,
          questionPrompt: step.check_question.prompt,
          studentWrongAnswer: wrongAnswerText,
          referenceAnswer: step.check_question.reference_answer,
          depthLevel: lecture.depth_level,
          learnerMode: lecture.learner_mode,
          personaName: lecture.persona_name,
          groundingText: grounding.groundingText,
        });
      }

      if (actor.student_id) {
        upsertStudentRapport({
          student_id: actor.student_id,
          subject_id: lecture.subject_id ?? null,
          strength: evaluation.correct ? step.concept_name || step.title : undefined,
          struggle: !evaluation.correct ? step.concept_name || step.title : undefined,
          last_topic: lecture.topic,
        });
      }

      res.json({
        correct: evaluation.correct,
        feedback: evaluation.feedback,
        alternative,
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/lecture/:lectureId/simpler', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const lectureId = parseId(req.params.lectureId);
      const stepIndex = Number(req.body?.step_index ?? 0);
      if (!lectureId) {
        res.status(400).json({ error: 'Invalid lecture ID.' });
        return;
      }
      const lecture = getStructuredLectureScriptById(lectureId);
      if (!lecture) {
        res.status(404).json({ error: 'Lecture script not found.' });
        return;
      }
      const step = lecture.steps[stepIndex] ?? lecture.steps[0];
      if (!step) {
        res.status(404).json({ error: 'Step not found.' });
        return;
      }
      const grounding = await resolveGroundingContext({
        topic: lecture.topic,
        subjectId: lecture.subject_id,
        unitId: lecture.unit_id,
        moduleId: lecture.module_id,
      });
      const simpler = await generateAlternativeExplanation({
        topic: lecture.topic,
        stepTitle: step.title,
        originalSpeech: step.speech,
        questionPrompt: `Explain "${step.title}" in much simpler everyday intuition.`,
        studentWrongAnswer: 'Learner clicked Simpler button requesting an easier breakdown.',
        referenceAnswer: step.speech,
        depthLevel: 'beginner',
        learnerMode: lecture.learner_mode,
        personaName: lecture.persona_name,
        groundingText: grounding.groundingText,
      });
      res.json({ simpler });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/lecture/:lectureId/interrupt', async (req, res) => {
    const actor = requireAuth(req, res);
    if (!actor) return;
    try {
      const lectureId = parseId(req.params.lectureId);
      const stepIndex = Number(req.body?.step_index ?? 0);
      const question = String(req.body?.question ?? '').trim();
      if (!lectureId || !question) {
        res.status(400).json({ error: 'Lecture ID and question are required.' });
        return;
      }
      const lecture = getStructuredLectureScriptById(lectureId);
      if (!lecture) {
        res.status(404).json({ error: 'Lecture script not found.' });
        return;
      }
      const step = lecture.steps[stepIndex] ?? lecture.steps[0];
      const grounding = await resolveGroundingContext({
        topic: lecture.topic,
        subjectId: lecture.subject_id,
        unitId: lecture.unit_id,
        moduleId: lecture.module_id,
      });

      const resolved = await generateAlternativeExplanation({
        topic: lecture.topic,
        stepTitle: step?.title || lecture.topic,
        originalSpeech: step?.speech || lecture.topic,
        questionPrompt: `Raised-hand question from learner during "${step?.title}": ${question}`,
        studentWrongAnswer: question,
        referenceAnswer: step?.speech || lecture.topic,
        depthLevel: lecture.depth_level,
        learnerMode: lecture.learner_mode,
        personaName: lecture.persona_name,
        groundingText: grounding.groundingText,
      });

      if (actor.student_id) {
        upsertStudentRapport({
          student_id: actor.student_id,
          subject_id: lecture.subject_id ?? null,
          last_question: question.slice(0, 220),
          last_topic: lecture.topic,
        });
      }

      res.json({
        answer: resolved.speech,
        board: resolved.board,
        pause_ms: resolved.pause_ms,
        syllabus_citation: step?.syllabus_citation || lecture.grounding_sources[0] || lecture.topic,
        resume_bridge: `Now let us resume Step ${stepIndex + 1}: ${step?.title || lecture.topic}.`,
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // FACULTY LEARNING PORTAL (PEER TRACKS, PROGRESS & COMPLETION RECORDS)
  // ---------------------------------------------------------------------------
  app.get('/api/faculty-learning/catalog', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty', 'exam_cell']);
    if (!actor) return;
    try {
      const userEmail = actor.email || getUserByRole(actor.role)?.email || `${actor.role}@schola.edu`;
      const modules = getFacultyCatalogWithDynamicSubjects();
      const progress = listFacultyProgress(userEmail);
      const allProgress = listFacultyProgress();
      res.json({ modules, progress, all_progress: allProgress });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/faculty-learning/progress', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty', 'exam_cell']);
    if (!actor) return;

    try {
      const userRecord = getUserByRole(actor.role);
      const userEmail = userRecord?.email ?? `${actor.role}@schola.edu`;
      const moduleId = String(req.body?.module_id ?? '').trim();
      const moduleTitle = String(req.body?.module_title ?? '').trim();
      const track =
        req.body?.track === 'teaching_methods' ? 'teaching_methods' : 'subject_upskilling';
      const depthLevel =
        req.body?.depth_level === 'advanced'
          ? 'advanced'
          : req.body?.depth_level === 'intermediate'
            ? 'intermediate'
            : 'beginner';
      const segmentsCompleted = Math.max(0, Math.min(20, Number(req.body?.segments_completed ?? 0)));
      const totalSegments = Math.max(1, Math.min(20, Number(req.body?.total_segments ?? 6)));
      const diagnosticScore =
        req.body?.diagnostic_score !== undefined && req.body?.diagnostic_score !== null
          ? Number(req.body.diagnostic_score)
          : null;
      const diagnosticTotal =
        req.body?.diagnostic_total !== undefined && req.body?.diagnostic_total !== null
          ? Number(req.body.diagnostic_total)
          : null;

      if (!moduleId || !moduleTitle) {
        res.status(400).json({ error: 'module_id and module_title are required.' });
        return;
      }

      const record = upsertFacultyProgress({
        user_email: userEmail,
        user_name: actor.name,
        module_id: moduleId,
        module_title: moduleTitle,
        track,
        depth_level: depthLevel,
        diagnostic_score: diagnosticScore,
        diagnostic_total: diagnosticTotal,
        segments_completed: segmentsCompleted,
        total_segments: totalSegments,
      });

      if (record.completed) {
        recordAudit(actor.role, 'faculty_learning:module_completed', moduleId, {
          track,
          completion_code: record.completion_code,
          depth_level: depthLevel,
        });
      }

      res.json({ record, progress: listFacultyProgress(userEmail) });
    } catch (err) {
      handleError(res, err);
    }
  });

  // ---------------------------------------------------------------------------
  // 10-TOPIC TEACHING QUALITY BENCHMARK HARNESS (EVIDENCE OVER IMPRESSIONS)
  // ---------------------------------------------------------------------------
  app.get('/api/admin/quality-benchmark', (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;
    try {
      res.json({
        topics: QUALITY_BENCHMARK_TOPICS,
        runs: listQualityBenchmarkRuns(20),
      });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.post('/api/admin/quality-benchmark/run', async (req, res) => {
    const actor = requireRoles(req, res, ['admin', 'hod', 'faculty']);
    if (!actor) return;

    try {
      const requestedIds = Array.isArray(req.body?.topic_ids)
        ? (req.body.topic_ids as unknown[]).map((v) => String(v))
        : null;
      const runLabel =
        String(req.body?.run_label ?? '').trim() ||
        `Benchmark Run · ${new Date().toISOString().slice(0, 16).replace('T', ' ')}`;

      const selectedTopics =
        requestedIds && requestedIds.length > 0
          ? QUALITY_BENCHMARK_TOPICS.filter((t) => requestedIds.includes(t.id))
          : QUALITY_BENCHMARK_TOPICS;

      if (selectedTopics.length === 0) {
        res.status(400).json({ error: 'No valid benchmark topics matched topic_ids.' });
        return;
      }

      const qualityBot = getSystemPersona('quality');
      emitBotState(
        qualityBot,
        'grading',
        `Scoring ${selectedTopics.length} benchmark topics (correctness, examples, pace, check question)`
      );

      // Run in controlled batches of 2 to keep Gemini throughput fast and rate-limit safe
      const scores = [];
      for (let i = 0; i < selectedTopics.length; i += 2) {
        const batch = selectedTopics.slice(i, i + 2);
        const batchResults = await Promise.all(
          batch.map((topic) => evaluateQualityBenchmarkTopic(topic))
        );
        scores.push(...batchResults);
      }

      const run = saveQualityBenchmarkRun({
        run_label: runLabel,
        topic_scores: scores,
      });

      recordQualityRun(
        'pre_class_prep',
        run.pass_rate_pct >= 70,
        scores.reduce((acc, s) => acc + s.latency_ms, 0),
        `10-Topic Teaching Benchmark: ${run.avg_total_score}/20 (${run.pass_rate_pct}% pass)`
      );

      recordAudit(actor.role, 'quality_benchmark:completed', String(run.id), {
        topics_evaluated: run.topics_evaluated,
        avg_total_score: run.avg_total_score,
        pass_rate_pct: run.pass_rate_pct,
        delta_vs_previous: run.delta_vs_previous,
      });

      setTimeout(() => emitBotState(qualityBot, 'idle'), 2000);

      res.status(201).json({ run, runs: listQualityBenchmarkRuns(20) });
    } catch (err) {
      handleError(res, err);
    }
  });

  app.get('/favicon.ico', (_req, res) => {
    res.status(204).end();
  });

  app.use((err: unknown, _req: Request, res: Response, _next: express.NextFunction) => {
    handleError(res, err, 400);
  });

  // ---------------------------------------------------------------------------
  // VITE MIDDLEWARE (DEV) / STATIC DIST (PROD)
  // ---------------------------------------------------------------------------
  if (!isProduction) {
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: false, ws: false },
      appType: 'spa',
    });

    // HMR/WebSocket is disabled in this preview environment; serve a clean
    // WebSocket-free @vite/client shim so CSS injection (updateStyle) works
    // without Vite 8 opening a failing HMR WebSocket in the browser.
    app.get('/@vite/client', (_req, res) => {
      res.type('application/javascript').send(`
const sheetsMap = new Map();
export function updateStyle(id, content) {
  let style = sheetsMap.get(id);
  if (!style) {
    style = document.createElement('style');
    style.setAttribute('type', 'text/css');
    style.setAttribute('data-vite-dev-id', id);
    style.textContent = content;
    document.head.appendChild(style);
    sheetsMap.set(id, style);
  } else {
    style.textContent = content;
  }
}
export function removeStyle(id) {
  const style = sheetsMap.get(id);
  if (style) {
    document.head.removeChild(style);
    sheetsMap.delete(id);
  }
}
export function injectQuery(url, queryToInject) {
  if (!url.startsWith('.') && !url.startsWith('/')) return url;
  const pathname = url.replace(/[?#].*$/, '');
  const search = url.slice(pathname.length).replace(/#.*$/, '');
  const hash = url.slice(pathname.length + search.length);
  return pathname + (search ? search + '&' : '?') + queryToInject + hash;
}
export function createHotContext() {
  const noop = () => {};
  return {
    data: {},
    accept: noop,
    acceptExports: noop,
    dispose: noop,
    prune: noop,
    invalidate: noop,
    on: noop,
    off: noop,
    send: noop,
  };
}
export class ErrorOverlay extends HTMLElement {}
`);
    });

    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build artifacts not found.');
      }
    });
  }

  // Recover any stale prepping units or interrupted running jobs left over from a prior crash/restart
  const staleUnits = db
    .prepare("SELECT id FROM units WHERE prep_status = 'prepping'")
    .all() as Array<{ id: number }>;
  for (const row of staleUnits) {
    const u = getUnitById(row.id);
    const hasPublished = (u?.materials ?? []).some((m) => m.published);
    const restoredStatus = hasPublished
      ? 'published'
      : (u?.materials?.length ?? 0) > 0
        ? 'draft'
        : 'pending';
    db.prepare('UPDATE units SET prep_status = ? WHERE id = ?').run(restoredStatus, row.id);
  }
  db.prepare(
    `UPDATE timetable_jobs
     SET status = 'scheduled', last_message = 'Recovered after server restart; ready to run'
     WHERE status = 'running'`
  ).run();

  startAutonomousScheduler(schedulerCallbacks);

  server.listen(PORT, '0.0.0.0', () => {
    console.log(`Schola Autonomy Smart Classroom running at http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
