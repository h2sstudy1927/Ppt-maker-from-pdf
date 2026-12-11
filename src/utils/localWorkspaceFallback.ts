import type {
  AiWorkspaceTaskPlan,
  ExtractedQuestion,
  WorkspaceFileRole,
  WorkspaceOutputFormat,
  WorkspacePptxConfig,
  WorkspaceTaskStep,
  WorkspaceUploadedFile,
} from '../types';
import { parseLocalSlideCommand } from './localSlideCommandParser';

interface SubjectRule {
  subject: string;
  aliases: string[];
  keywords: RegExp;
}

const SUBJECT_RULES: SubjectRule[] = [
  {
    subject: 'Economics',
    aliases: ['economics', 'economy', 'economic'],
    keywords:
      /\b(gdp|gnp|inflation|deflation|rbi|reserve bank|repo rate|reverse repo|fiscal|monetary|budget|tax|gst|tariff|subsidy|balance of payments|current account|capital account|imf|world bank|wto|niti aayog|five year plan|poverty|unemployment|microeconomics|macroeconomics|demand curve|elasticity|monopoly|oligopoly|cpi|wpi|sebi|banking|credit|recession|stagflation|national income|per capita|disinvestment|fdi|forex|exchange rate)\b/i,
  },
  {
    subject: 'Geography',
    aliases: ['geography', 'geographical'],
    keywords:
      /\b(river|plateau|mountain|pass|monsoon|latitude|longitude|equator|tropic|cyclone|anticyclone|ocean current|soil|alluvial|black soil|laterite|tectonic|earthquake|volcano|glacier|delta|estuary|strait|peninsula|archipelago|himalaya|western ghats|eastern ghats|deccan|ganga|brahmaputra|indus|godavari|narmada|tapi|kaveri|climate|rainfall|isotherm|isobar|troposphere|stratosphere|mineral|bauxite|iron ore|coal|census|population density)\b/i,
  },
  {
    subject: 'Environment',
    aliases: ['environment', 'environmental', 'ecology', 'ecological'],
    keywords:
      /\b(biodiversity|ecosystem|biosphere|national park|wildlife sanctuary|ramsar|wetland|mangrove|coral reef|climate change|greenhouse|carbon|ozone|montreal protocol|kyoto|paris agreement|unfccc|iucn|red data|endangered|tiger reserve|project tiger|deforestation|pollution|aqi|eutrophication|bioaccumulation|food chain|trophic|biome|flora|fauna|conservation|sustainable|cop2|cop3|invasive species|eia)\b/i,
  },
  {
    subject: 'Mathematics',
    aliases: ['mathematics', 'maths', 'math', 'quantitative', 'quant', 'arithmetic'],
    keywords:
      /\b(equation|polynomial|derivative|integral|matrix|matrices|determinant|vector|probability|permutation|combination|trigonometry|sin|cos|tan|logarithm|log|quadratic|triangle|circle|radius|diameter|perimeter|area|volume|hypotenuse|theorem|pythagoras|prime number|lcm|hcf|ratio|proportion|percentage|compound interest|simple interest|profit|loss|speed|distance|average|median|mode|variance|standard deviation|eigenvalue|limit|continuity|differentiable)\b|[∫∑√πθ±≤≥≠∞]/i,
  },
  {
    subject: 'Physics',
    aliases: ['physics'],
    keywords:
      /\b(velocity|acceleration|momentum|force|newton|gravity|gravitational|joule|watt|energy|kinetic|potential|thermodynamics|entropy|electric|voltage|current|resistance|ohm|capacitor|inductor|magnetic|flux|tesla|weber|optics|refraction|reflection|diffraction|interference|lens|mirror|wavelength|frequency|photon|quantum|relativity|nuclear|radioactive|half-life|isotope|semiconductor|diode|transistor|bernoulli|pascal|archimedes)\b/i,
  },
  {
    subject: 'Chemistry',
    aliases: ['chemistry', 'chemical'],
    keywords:
      /\b(atom|molecule|element|compound|periodic table|isotope|valency|covalent|ionic|hydrogen bond|acid|base|alkali|ph value|salt|oxidation|reduction|redox|catalyst|polymer|hydrocarbon|alkane|alkene|alkyne|benzene|ester|alcohol|aldehyde|ketone|molarity|molality|avogadro|enthalpy|gibbs|electrolysis|alloy|metallurgy|halogens|noble gas|lanthanide|actinide|isomer)\b/i,
  },
  {
    subject: 'Biology',
    aliases: ['biology', 'biological', 'botany', 'zoology', 'life science'],
    keywords:
      /\b(cell|mitochondria|chloroplast|nucleus|dna|rna|gene|chromosome|mitosis|meiosis|photosynthesis|respiration|enzyme|hormone|vitamin|protein|carbohydrate|lipid|blood|hemoglobin|heart|kidney|nephron|neuron|brain|immune|antibody|vaccine|bacteria|virus|fungus|protozoa|malaria|tuberculosis|xylem|phloem|stomata|pollination|genetics|mendel|evolution|darwin|taxonomy)\b/i,
  },
  {
    subject: 'History',
    aliases: ['history', 'historical'],
    keywords:
      /\b(harappa|indus valley|vedic|maurya|ashoka|gupta|chola|mughal|akbar|aurangzeb|maratha|shivaji|vijayanagara|delhi sultanate|british|east india company|revolt of 1857|gandhi|nehru|subhas chandra bose|quit india|non-cooperation|civil disobedience|satyagraha|indian national congress|partition|viceroy|governor-general|treaty|battle of|dynasty|inscription|buddhism|jainism|renaissance|world war|french revolution|cold war)\b/i,
  },
  {
    subject: 'Polity',
    aliases: ['polity', 'political science', 'constitution', 'civics', 'governance'],
    keywords:
      /\b(constitution|fundamental rights|directive principles|dpsp|parliament|lok sabha|rajya sabha|president|prime minister|governor|chief minister|supreme court|high court|judicial review|writ|habeas corpus|mandamus|article \d+|amendment|schedule|panchayati raj|municipality|election commission|cag|attorney general|finance commission|federalism|bill|ordinance|speaker|impeachment|citizenship|preamble)\b/i,
  },
  {
    subject: 'Reasoning',
    aliases: ['reasoning', 'logical reasoning', 'mental ability', 'aptitude'],
    keywords:
      /\b(syllogism|coding|decoding|blood relation|seating arrangement|direction sense|mirror image|water image|odd one out|series|missing number|venn diagram|statement and conclusion|assumption|inference|analogy|puzzles?|clock|calendar)\b/i,
  },
  {
    subject: 'English',
    aliases: ['english', 'grammar', 'comprehension', 'vocabulary'],
    keywords:
      /\b(synonym|antonym|idiom|phrase|one word substitution|active voice|passive voice|direct speech|indirect speech|preposition|conjunction|tense|error spotting|fill in the blank|cloze test|passage|reading comprehension|spelling|correct sentence)\b/i,
  },
  {
    subject: 'Computer Science',
    aliases: ['computer', 'computer science', 'it', 'information technology', 'computing'],
    keywords:
      /\b(cpu|ram|rom|cache|operating system|algorithm|data structure|database|sql|http|tcp|ip address|dns|firewall|encryption|malware|phishing|binary|hexadecimal|compiler|interpreter|python|java|html|css|cloud computing|artificial intelligence|machine learning|bandwidth|router|protocol)\b/i,
  },
];

const DEVANAGARI_RE = /[\u0900-\u097F]/;
const MATH_RE = /[√∫∑πθ±≤≥≠∞²³]|\\frac|\b(sin|cos|tan|log|sqrt)\s*\(/i;
const ANSWER_KEY_RE = /\b(answer\s*key|solutions?\s*booklet|detailed\s+explanations?|correct\s+answer)\b/i;

function detectSubjectsFromText(text: string): string[] {
  const scores: Array<{ subject: string; hits: number }> = [];
  for (const rule of SUBJECT_RULES) {
    const globalRe = new RegExp(rule.keywords.source, 'gi');
    const matches = text.match(globalRe);
    if (matches && matches.length >= 2) {
      scores.push({ subject: rule.subject, hits: matches.length });
    }
  }
  scores.sort((a, b) => b.hits - a.hits);
  return scores.slice(0, 4).map((s) => s.subject);
}

/**
 * Deterministic file-understanding analyzer used ONLY when no /api backend is
 * mounted (such as static GitHub Pages deployments).
 */
export function analyzeWorkspaceFilesLocally(files: WorkspaceUploadedFile[]): Array<{
  fileId: string;
  detectedRole: WorkspaceFileRole;
  summary: string;
  detectedSubjects: string[];
  hasHindiContent: boolean;
  hasMathNotation: boolean;
  isAnswerKey: boolean;
}> {
  return files.map((file) => {
    const sample = `${file.name}\n${file.rawText.slice(0, 12000)}`;
    const hasHindiContent = DEVANAGARI_RE.test(sample);
    const hasMathNotation = MATH_RE.test(sample);
    const isAnswerKey =
      ANSWER_KEY_RE.test(file.name) ||
      (ANSWER_KEY_RE.test(sample.slice(0, 1200)) && file.parsedQuestions.length === 0);
    const detectedSubjects = detectSubjectsFromText(sample);

    let detectedRole: WorkspaceFileRole = file.role;
    if (file.format === 'PPTX' || file.format === 'PPT') {
      detectedRole = 'master-pptx';
    } else if (isAnswerKey) {
      detectedRole = 'reference';
    } else if (file.parsedQuestions.length > 0) {
      detectedRole = 'question-paper';
    } else if (file.format === 'PNG' || file.format === 'JPG' || file.format === 'JPEG') {
      detectedRole = 'supporting';
    } else {
      detectedRole = 'source';
    }

    let summary: string;
    if (detectedRole === 'master-pptx') {
      summary = `PowerPoint presentation template with ${file.slideCount ?? 1} slide${(file.slideCount ?? 1) === 1 ? '' : 's'} ready for layout-preserving question insertion.`;
    } else if (detectedRole === 'reference') {
      summary = `Reference / answer-key document (${file.format}) suitable for attaching explanations or cross-checking answers.`;
    } else if (file.parsedQuestions.length > 0) {
      const subjPart =
        detectedSubjects.length > 0 ? ` covering ${detectedSubjects.slice(0, 2).join(' & ')}` : '';
      const langPart = hasHindiContent ? ' (bilingual Hindi/English)' : '';
      summary = `Question paper with ${file.parsedQuestions.length} parsed questions${subjPart}${langPart}.`;
    } else {
      summary = `${file.format} source document (${file.pageCount ?? 1} page${(file.pageCount ?? 1) === 1 ? '' : 's'}) ready for extraction or compilation.`;
    }

    return {
      fileId: file.id,
      detectedRole,
      summary,
      detectedSubjects,
      hasHindiContent,
      hasMathNotation,
      isAnswerKey,
    };
  });
}

/**
 * Deterministic question subject classifier used ONLY on static hosts where
 * /api/workspace/classify-questions is unavailable.
 */
export function classifyQuestionsLocally(
  questions: ExtractedQuestion[],
  targetSubjects: string[],
): Array<{ id: string; subject: string; topic: string; matchesTarget: boolean }> {
  const normalizedTargets = targetSubjects
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);

  const matchedRules = SUBJECT_RULES.filter((rule) =>
    normalizedTargets.some(
      (t) =>
        rule.subject.toLowerCase().includes(t) ||
        t.includes(rule.subject.toLowerCase()) ||
        rule.aliases.some((a) => t.includes(a) || a.includes(t)),
    ),
  );

  return questions.map((q) => {
    const haystack = `${q.stem} ${q.options.join(' ')} ${q.topic ?? ''} ${q.passageText ?? ''}`;
    let bestSubject = q.topic || 'General';
    let bestHits = 0;

    for (const rule of SUBJECT_RULES) {
      const matches = haystack.match(new RegExp(rule.keywords.source, 'gi'));
      const hits = matches ? matches.length : 0;
      if (hits > bestHits) {
        bestHits = hits;
        bestSubject = rule.subject;
      }
    }

    const matchesByRule = matchedRules.some((rule) => rule.keywords.test(haystack));
    const matchesByLiteral = normalizedTargets.some((t) =>
      haystack.toLowerCase().includes(t),
    );

    return {
      id: q.id,
      subject: bestSubject,
      topic: bestSubject,
      matchesTarget: matchesByRule || matchesByLiteral,
    };
  });
}

function extractRequestedSubjects(lower: string): string[] {
  const found: string[] = [];
  for (const rule of SUBJECT_RULES) {
    if (
      rule.aliases.some((alias) =>
        new RegExp(`\\b${alias.replace(/\s+/g, '\\s+')}\\b`, 'i').test(lower),
      )
    ) {
      // Avoid matching "english" when user only says "retain english" / "english only" for Hindi removal
      if (
        rule.subject === 'English' &&
        /\b(remove|exclude|without)\s+hindi\b|\b(retain|keep|only)\s+english\b|\benglish\s+(questions|only)\b/i.test(
          lower,
        ) &&
        !/\benglish\s+(grammar|section|vocabulary|comprehension|subject)\b/i.test(lower)
      ) {
        continue;
      }
      found.push(rule.subject);
    }
  }
  return Array.from(new Set(found));
}

function extractRequestedRange(lower: string): { rangeFrom?: number; rangeTo?: number } {
  const firstMatch = lower.match(/\bfirst\s+(\d{1,4})\s+(?:questions?|qs?|mcqs?|items?|slides?)\b/i);
  if (firstMatch) {
    const n = parseInt(firstMatch[1], 10);
    if (Number.isFinite(n) && n > 0) return { rangeFrom: 1, rangeTo: n };
  }

  const fromToMatch = lower.match(
    /\b(?:questions?|qs?|from|q\.?)\s*(\d{1,4})\s*(?:to|-|–|through)\s*(\d{1,4})\b/i,
  );
  if (fromToMatch) {
    const a = parseInt(fromToMatch[1], 10);
    const b = parseInt(fromToMatch[2], 10);
    if (Number.isFinite(a) && Number.isFinite(b) && b >= a) {
      return { rangeFrom: a, rangeTo: b };
    }
  }

  const upToMatch = lower.match(/\b(?:up\s*to|till|until)\s*(?:question|q\.?)?\s*(\d{1,4})\b/i);
  if (upToMatch) {
    const n = parseInt(upToMatch[1], 10);
    if (Number.isFinite(n) && n > 0) return { rangeFrom: 1, rangeTo: n };
  }

  return {};
}

function detectRequestedOutputs(
  lower: string,
  hasMasterPptx: boolean,
  isCompareDupes: boolean,
  isFollowUpPptx: boolean,
  baseName: string,
  title: string,
): Array<{ format: WorkspaceOutputFormat; fileName: string; title: string }> {
  const formats: WorkspaceOutputFormat[] = [];
  const wantsPptx =
    /\b(pptx?|powerpoint|presentation|slides?|deck|into\s+(?:this|the|my|uploaded)\s+(?:ppt|pptx|template))\b/i.test(
      lower,
    );
  const wantsDocx =
    /\b(docx|word\s+(?:file|doc|document)|separate\s+word|one\s+word|export\s+(?:as\s+)?doc)\b/i.test(
      lower,
    );
  const wantsPdf = /\b(export|create|generate|save|as\s+a?)\s+pdf\b|\bpdf\s+(?:file|document|report)\b/i.test(lower);
  const wantsXlsx = /\b(xlsx|excel|spreadsheet|sheet)\b/i.test(lower);
  const wantsTxt = /\b(txt|plain\s*text|text\s*file)\b/i.test(lower);

  if (wantsDocx) formats.push('DOCX');
  if (wantsPptx) formats.push('PPTX');
  if (wantsPdf) formats.push('PDF');
  if (wantsXlsx) formats.push('XLSX');
  if (wantsTxt) formats.push('TXT');

  if (formats.length === 0) {
    if (isFollowUpPptx || (hasMasterPptx && !isCompareDupes)) {
      formats.push('PPTX');
    } else {
      formats.push('DOCX');
    }
  }

  return formats.map((format) => ({
    format,
    fileName: `${baseName}.${format.toLowerCase()}`,
    title,
  }));
}

/**
 * Deterministic natural-language task planner used ONLY when the app runs on a
 * static-only host (like GitHub Pages) where POST /api/workspace/plan returns 405/404.
 */
export function planWorkspaceTaskLocally(params: {
  instruction: string;
  files: WorkspaceUploadedFile[];
  activeQuestionsCount: number;
  activeTemplateFileId: string | null;
  activePptxConfig: WorkspacePptxConfig;
  existingOutputs: Array<{
    fileName: string;
    format: string;
    questionCount: number;
    slideCount?: number;
  }>;
}): AiWorkspaceTaskPlan {
  const { instruction, files, activeQuestionsCount, activeTemplateFileId } = params;
  const lower = instruction.toLowerCase().trim();

  if (files.length === 0 && activeQuestionsCount === 0) {
    return {
      intent: 'analyze-qa',
      isSimpleDirectExecution: false,
      needsClarification: true,
      clarificationQuestion:
        'Please upload at least one question paper (PDF, DOCX, TXT, or exam image) or add a saved question set before running this instruction.',
      summary: 'No files are uploaded in the workspace yet.',
      useActiveSessionQuestions: false,
      relevantFileIds: [],
      steps: [],
      operations: {
        subjectFilter: [],
        excludeHindi: false,
        preserveOriginalNumbering: true,
        continuousNumbering: false,
        preserveUploadedOrder: true,
        deduplicateMode: 'none',
        includeExplanations: false,
        includePassages: true,
        outputs: [],
      },
    };
  }

  // Identify master PPTX template and source documents (never assuming file #1 is the source)
  const templateFiles = files.filter(
    (f) => f.role === 'master-pptx' || Boolean(f.pptxTemplate),
  );
  const templateFile =
    templateFiles.find((f) => f.id === activeTemplateFileId) ?? templateFiles[0];

  const referenceFiles = files.filter((f) => f.role === 'reference' || f.isAnswerKey);
  const nonTemplateSources = files.filter(
    (f) =>
      f.id !== templateFile?.id &&
      f.role !== 'master-pptx' &&
      f.role !== 'reference' &&
      (f.parsedQuestions.length > 0 || f.rawText.trim().length > 20 || Boolean(f.pageImages?.length)),
  );

  // Filter sources if user explicitly mentioned a format like "from the pdf" or "from the word file"
  let relevantSources = nonTemplateSources;
  if (
    /\b(?:this|the|uploaded)\s+pdf\b|\bfrom\s+(?:the\s+)?pdf\b/i.test(lower) &&
    nonTemplateSources.some((f) => f.format === 'PDF')
  ) {
    relevantSources = nonTemplateSources.filter((f) => f.format === 'PDF');
  } else if (
    /\b(?:this|the|uploaded)\s+(?:word|docx?)\b|\bfrom\s+(?:the\s+)?(?:word|docx?)\b/i.test(lower) &&
    nonTemplateSources.some((f) => f.format === 'DOCX' || f.format === 'DOC')
  ) {
    relevantSources = nonTemplateSources.filter(
      (f) => f.format === 'DOCX' || f.format === 'DOC',
    );
  }
  if (relevantSources.length === 0) {
    relevantSources = files.filter((f) => f.id !== templateFile?.id);
  }

  const localSlideCmd = parseLocalSlideCommand(instruction, {
    currentSlideIndex: params.activePptxConfig.selectedSlideIdx || 1,
  });
  const slidePatch = localSlideCmd.settingsPatch ?? {};
  const slideStyle = slidePatch.customStyle ?? {};

  const isFollowUpEdit =
    activeQuestionsCount > 0 &&
    !/\b(extract|compare|merge|combine|insert\s+(?:first|all|questions))\b/i.test(lower) &&
    (Object.keys(slidePatch).length > 0 ||
      Object.keys(slideStyle).length > 0 ||
      /\b(now|change|make|keep|update|also\s+export|convert\s+to)\b/i.test(lower));

  const isCompareDupes = /\b(compare|duplicate|duplicates|overlap|similar\s+questions)\b/i.test(lower);
  const removeDuplicates = /\b(remove|delete|deduplicate|drop)\s+(?:exact\s+)?duplicates?\b/i.test(lower);
  const excludeHindi = /\b(remove|exclude|strip|without)\s+hindi\b|\benglish\s+only\b|\bretain\s+english\b/i.test(lower);
  const continuousNumbering =
    /\b(continuous\s+numbering|sequential(?:ly)?|renumber|1\s*to\s*n)\b/i.test(lower);
  const preserveOriginalNumbering = !continuousNumbering;
  const includeExplanations =
    /\b(explanation|solution|answer\s*key|with\s+answers?)\b/i.test(lower) ||
    referenceFiles.length > 0;
  const subjectFilter = extractRequestedSubjects(lower);
  const { rangeFrom, rangeTo } = extractRequestedRange(lower);

  const primarySourceBase = (relevantSources[0]?.name || 'Alexandria_Questions')
    .replace(/\.[^.]+$/, '')
    .replace(/[^a-zA-Z0-9_\- ]+/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .slice(0, 42);
  const titleBase =
    subjectFilter.length > 0
      ? `${subjectFilter.join(' & ')} Questions`
      : primarySourceBase.replace(/_/g, ' ') || 'Alexandria Questions';
  const fileBase =
    subjectFilter.length > 0
      ? `${subjectFilter.join('_')}_Questions`
      : isCompareDupes
        ? 'Duplicate_Comparison_Report'
        : `${primarySourceBase || 'Alexandria'}_Output`;

  const hasPreviousPptx = params.existingOutputs.some((o) => o.format === 'PPTX');
  const outputs = detectRequestedOutputs(
    lower,
    Boolean(templateFile),
    isCompareDupes,
    isFollowUpEdit && hasPreviousPptx,
    fileBase,
    titleBase,
  );

  const wantsPptx = outputs.some((o) => o.format === 'PPTX');
  let questionsPerSlide: 1 | 2 | 3 = params.activePptxConfig.questionsPerSlide || 1;
  if (/\b2\s+questions?\s+per\s+slide\b|\btwo\s+questions?\s+per\s+slide\b/i.test(lower)) {
    questionsPerSlide = 2;
  } else if (/\b3\s+questions?\s+per\s+slide\b|\bthree\s+questions?\s+per\s+slide\b/i.test(lower)) {
    questionsPerSlide = 3;
  } else if (/\b(one|1)\s+question\s+per\s+slide\b/i.test(lower)) {
    questionsPerSlide = 1;
  }

  let intent: AiWorkspaceTaskPlan['intent'] = 'extract';
  if (outputs.length > 1) {
    intent = 'multi-output';
  } else if (isCompareDupes) {
    intent = 'compare-duplicates';
  } else if (isFollowUpEdit && wantsPptx) {
    intent = 'modify-pptx';
  } else if (wantsPptx) {
    intent = 'generate-pptx';
  } else if (relevantSources.length > 1 || /\b(merge|combine)\b/i.test(lower)) {
    intent = 'compile-merge';
  } else if (subjectFilter.length > 0 || excludeHindi) {
    intent = 'filter-export';
  }

  const steps: WorkspaceTaskStep[] = [];
  if (isFollowUpEdit) {
    steps.push({
      id: 'step-1',
      label: `Reuse ${activeQuestionsCount} active session questions`,
      operationType: 'read',
    });
  } else {
    steps.push({
      id: 'step-1',
      label: `Read ${relevantSources.map((f) => f.name).join(', ') || 'uploaded source documents'}`,
      operationType: 'read',
    });
    steps.push({
      id: 'step-2',
      label: rangeTo
        ? `Extract questions ${rangeFrom ?? 1}–${rangeTo} with all options attached`
        : 'Extract complete questions and group all options with their parent stems',
      operationType: 'extract',
    });
  }

  if (subjectFilter.length > 0 || excludeHindi) {
    const parts: string[] = [];
    if (subjectFilter.length > 0) parts.push(`filter for ${subjectFilter.join(', ')}`);
    if (excludeHindi) parts.push('remove Hindi content');
    steps.push({
      id: `step-${steps.length + 1}`,
      label: `${parts[0].charAt(0).toUpperCase()}${parts.join(' and ').slice(1)}`,
      operationType: 'filter',
    });
  }

  if (isCompareDupes || removeDuplicates || relevantSources.length > 1) {
    steps.push({
      id: `step-${steps.length + 1}`,
      label: isCompareDupes
        ? 'Compare documents and identify exact and similar duplicate questions'
        : 'Merge questions in order and check for duplicates',
      operationType: 'dedupe',
    });
  }

  if (wantsPptx) {
    steps.push({
      id: `step-${steps.length + 1}`,
      label: templateFile
        ? `Load master PowerPoint template (${templateFile.name}) and preserve slide design`
        : 'Prepare PowerPoint slide layout',
      operationType: 'template',
    });
    steps.push({
      id: `step-${steps.length + 1}`,
      label: `Insert ${questionsPerSlide === 1 ? 'one complete question per slide' : `${questionsPerSlide} questions per slide`} and validate layout`,
      operationType: 'validate',
    });
  } else {
    steps.push({
      id: `step-${steps.length + 1}`,
      label: 'Validate numbering, option alignment, and mathematical notation',
      operationType: 'validate',
    });
  }

  steps.push({
    id: `step-${steps.length + 1}`,
    label: `Generate downloadable ${outputs.map((o) => o.format).join(' + ')} output`,
    operationType: 'export',
  });

  const summaryParts: string[] = [];
  if (isFollowUpEdit) {
    summaryParts.push('Apply your updated formatting settings to the active session');
  } else {
    summaryParts.push(
      rangeTo
        ? `Extract questions ${rangeFrom ?? 1}–${rangeTo} from ${relevantSources.map((f) => f.name).join(', ')}`
        : `Process ${relevantSources.map((f) => f.name).join(', ')}`,
    );
  }
  if (subjectFilter.length > 0) summaryParts.push(`filter for ${subjectFilter.join(' & ')}`);
  if (excludeHindi) summaryParts.push('remove Hindi text');
  if (wantsPptx && templateFile) {
    summaryParts.push(`insert into "${templateFile.name}" (${questionsPerSlide} Q/slide)`);
  }
  summaryParts.push(`export ${outputs.map((o) => o.fileName).join(' and ')}`);

  return {
    intent,
    isSimpleDirectExecution:
      isFollowUpEdit || (relevantSources.length <= 1 && outputs.length === 1 && !isCompareDupes),
    needsClarification: false,
    summary: `${summaryParts.join(', ')}.`,
    useActiveSessionQuestions: isFollowUpEdit,
    relevantFileIds: relevantSources.map((f) => f.id),
    templateFileId: wantsPptx ? templateFile?.id : undefined,
    referenceFileIds: referenceFiles.map((f) => f.id),
    steps,
    operations: {
      subjectFilter,
      excludeHindi,
      preserveOriginalNumbering,
      continuousNumbering,
      preserveUploadedOrder: true,
      deduplicateMode: removeDuplicates
        ? 'remove-exact'
        : isCompareDupes
          ? 'report-only'
          : 'none',
      includeExplanations,
      includePassages: true,
      includeSectionHeadings: relevantSources.length > 1,
      includeSourceReferences: relevantSources.length > 1,
      pageBreaksBetweenFiles: /\bpage\s*break\b/i.test(lower),
      rangeFrom,
      rangeTo,
      outputs,
      pptxFormatting: wantsPptx
        ? {
            ...(slidePatch.placementMode ? { placementMode: slidePatch.placementMode } : {}),
            ...(slidePatch.optionLayout ? { optionLayout: slidePatch.optionLayout } : {}),
            ...(slideStyle.fontFamily ? { fontFamily: slideStyle.fontFamily } : {}),
            ...(typeof slideStyle.questionFontSizePt === 'number'
              ? { questionFontSizePt: slideStyle.questionFontSizePt }
              : typeof slidePatch.fontSizePt === 'number'
                ? { questionFontSizePt: slidePatch.fontSizePt }
                : {}),
            ...(typeof slideStyle.optionFontSizePt === 'number'
              ? { optionFontSizePt: slideStyle.optionFontSizePt }
              : typeof slidePatch.optionFontSizePt === 'number'
                ? { optionFontSizePt: slidePatch.optionFontSizePt }
                : {}),
            ...(slideStyle.textColorHex ? { textColorHex: slideStyle.textColorHex } : {}),
            ...(slideStyle.optionColorHex ? { optionColorHex: slideStyle.optionColorHex } : {}),
            ...(typeof slideStyle.boldStem === 'boolean' ? { boldStem: slideStyle.boldStem } : {}),
            ...(typeof slideStyle.boldOptions === 'boolean'
              ? { boldOptions: slideStyle.boldOptions }
              : {}),
            ...(typeof slideStyle.italicStem === 'boolean'
              ? { italicStem: slideStyle.italicStem }
              : {}),
            ...(slideStyle.align ? { align: slideStyle.align } : {}),
            ...(typeof slideStyle.lineSpacingPct === 'number'
              ? { lineSpacingPct: slideStyle.lineSpacingPct }
              : {}),
            ...(typeof slideStyle.paragraphSpacingPt === 'number'
              ? { paragraphSpacingPt: slideStyle.paragraphSpacingPt }
              : {}),
            ...(slideStyle.questionHeading ? { questionHeading: slideStyle.questionHeading } : {}),
            questionsPerSlide,
            preserveTemplateElements: true,
          }
        : undefined,
    },
  };
}
