/* 《中医药文化》中英文刊已出版样刊 PDF 版式与中文出版级校对规则库（纯本地运行） */
(function (root) {
  "use strict";

  const CJK_RE = /[\u4e00-\u9fff]/;
  const CJK_GLOBAL_RE = /[\u4e00-\u9fff]/g;
  const LATIN_GLOBAL_RE = /[A-Za-z]/g;
  const FW_ALNUM_RE = /[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]/g;

  // 保护白名单：避免误伤 URL / Email / DOI / ORCID / 小数 / 千分位 / 时间比值 / 章节编号
  const PROTECT_PATTERNS = [
    /https?:\/\/\S+/g,
    /www\.\S+/g,
    /[\w.\-+]+@[\w\-]+\.[\w.\-]+/g,
    /\b10\.\d{4,9}\/[^\s\u4e00-\u9fff]+/g,
    /\b\d{4}-\d{4}-\d{4}-\d{3}[\dX]\b/g,
    /\b(?:DOI|E-mail|Email|ORCID|ISBN|ISSN|URL)\s*:/gi,
    /\d+\.\d+/g,
    /\d{1,3}(?:,\d{3})+/g,
    /\b\d{1,2}:\d{2}\b/g,
    /(?:^|[\s(（;；])\d+(?:\.\d+)*\.(?=\s)/g,
    /^\s*\d+(?:\.\d+)*\.(?=[\u4e00-\u9fffA-Za-z])/g
  ];

  // 中文高频易混词与搭配提示（默认以批注提醒，避免误伤古文或特定语境）
  const ZH_CONFUSABLE_RULES = [
    { pattern: /通讯作者/g, replace: "通信作者", action: "revise", message: "《中医药文化》模板规范用词为“通信作者”" },
    { pattern: /截止(\s*(?:\d{4}|目前|当前|至今|现在))/g, replace: "截至$1", action: "comment", message: "表示“到某时间为止”通常用“截至”（如“截至2026年”），请核对" },
    { pattern: /即然/g, replace: "既然", action: "revise", message: "错别字：“即然”应为“既然”" },
    { pattern: /做为/g, replace: "作为", action: "revise", message: "规范用词：“做为”应为“作为”" },
    { pattern: /以经/g, replace: "已经", action: "revise", message: "错别字：“以经”应为“已经”" },
    { pattern: /必需(要|须|先|在|加强|重视|坚持|做到)/g, replace: "必须$1", action: "comment", message: "副词位置（修饰动词）一般用“必须”，请核对" },
    { pattern: /反应出|反应了/g, replace: null, action: "comment", message: "表示“把客观情况表达/显现出来”通常用“反映”，请核对" },
    { pattern: /原因是.{1,25}造成的/g, replace: null, action: "comment", message: "疑似句式杂糅（“原因是……造成的”），建议保留其一" },
    { pattern: /通过.{1,25}使/g, replace: null, action: "comment", message: "疑似“通过……使……”导致句子缺主语，请核对" },
    { pattern: /和、|、和|、及|、与|、或|、以及/g, replace: null, action: "comment", message: "顿号通常不与“和/及/与/或/以及”连用，请核对" },
    { pattern: /《[^》]*《[^》]*》/g, replace: null, action: "comment", message: "书名号嵌套时内层应使用单书名号〈〉" },
    { pattern: /……[。]/g, replace: "……", action: "comment", message: "GB/T 15834：省略号后一般不再加句号，请核对" },
    { pattern: /蔵腑|藏腑/g, replace: null, action: "comment", message: "现代行文规范为“脏腑”（如系古籍原文请保留）" },
    // 编辑部《常见错字和术语表》并入规则（药名/古籍仅提醒，不自动改字）
    { pattern: /针炙/g, replace: "针灸", action: "revise", message: "错别字：“针炙”应为“针灸”（古籍/人名除外）" },
    { pattern: /布署/g, replace: "部署", action: "revise", message: "规范用字：“布署”应为“部署”" },
    { pattern: /寒喧/g, replace: "寒暄", action: "revise", message: "规范用字：“寒喧”应为“寒暄”" },
    { pattern: /证侯/g, replace: "证候", action: "comment", message: "易错词：“证侯”建议改为“证候”（古籍版刻原文照录除外）" },
    { pattern: /脉像/g, replace: "脉象", action: "comment", message: "易错词：“脉像”建议改为“脉象”（古书引文除外）" },
    { pattern: /付子|付片/g, replace: null, action: "comment", message: "药名核对：“付子/付片”疑为“附子/附片”（药名属保护内容，仅提醒不自动改）" },
    { pattern: /既使/g, replace: "即使", action: "comment", message: "易错词：表示假设时应为“即使”，请核对" },
    { pattern: /痹症|痹病/g, replace: "痹证", action: "comment", message: "国标规范病名建议用“痹证”（引古书原文保留）" },
    { pattern: /辩证论治|辨症论治/g, replace: "辨证论治", action: "comment", message: "规范中医词建议用“辨证论治”（哲学“辩证法”除外）" },
    { pattern: /黃耆/g, replace: "黄芪", action: "comment", message: "《中国药典》现代论述规范为“黄芪”（古籍原话保留“黃耆”）" },
    { pattern: /其它/g, replace: "其他", action: "comment", message: "出版用字习惯：现代白话句一般用“其他”，请核对" },
    { pattern: /新冠病毒肺炎/g, replace: "新型冠状病毒感染", action: "comment", message: "2023年后现行规范名称为“新型冠状病毒感染”（历史文献原话保留）" }
  ];

  // 中文编校红线（源自《不能用和要慎用的词》：绝不自动改，一律标红批注提醒编辑人工把关）
  const ZH_REDLINE_RULES = [
    {
      pattern: /疗效最佳|最先进制法|最高技术|根治|彻底治愈|药到病除|100%有效|安全预防|安全无副作用|无任何毒副作用|药之王|国家级新药|祖传秘方|神效/g,
      message: "[编校红线·夸大疗效] 禁用/慎用绝对化或疗效保证表述（如为古籍原话请保留并注明出处），请人工把关。"
    },
    {
      pattern: /中港|中澳|内港|内澳|两岸三地|两岸四地|中、港、台|台湾政府|台湾总统|总统府|行政院|立法院|国立台湾大学|台湾金门县|台湾离岛|台语|两岸华语|台湾原住民|荷治|日治|福摩萨|福尔摩莎|尖阁群岛|斯普拉特利群岛|东突厥斯坦|北朝鲜|前苏联/g,
      message: "[编校红线·涉港澳台/主权/称谓] 请按新华社禁用词和慎用词规范人工核查并改写（严禁自动替换）。"
    },
    {
      pattern: /蒙族|维族|鲜族|蒙古大夫|残废人|瞎子|聋子|弱智|呆子/g,
      message: "[编校红线·民族/社会称谓] 请核对规范全称或礼貌用语（如蒙古族/维吾尔族/朝鲜族/残疾人/盲人/聋人等）。"
    }
  ];

  // 英文编校红线（源自《不能用和要慎用的词》与《PAP单篇上线责编审校表》：绝不自动改，一律批注人工把关）
  const EN_REDLINE_RULES = [
    {
      pattern: /\b(?:Republic of China|Republic of Taiwan|National Science Council of Taiwan|Executive Yuan,\s*Taiwan|National Taiwan University|National\s+[A-Za-z\s]{1,35}\s+University[,\s]+Taiwan|North Korea)\b/gi,
      message: "[Editorial Redline] Sovereignty/Taiwan/country naming issue per editorial guidelines & PAP checklist. Editor must review manually (do NOT auto-replace)."
    },
    {
      pattern: /\bmainland China\b/gi,
      message: "[Editorial Redline] Per PAP checklist, avoid using 'mainland China'; review context and confirm standard phrasing manually."
    },
    {
      pattern: /\bChinese mainland\b/gi,
      skipIfParaHas: /Taiwan/i,
      message: "[Editorial Redline] Per PAP checklist, do not use 'Chinese mainland' when Taiwan is not mentioned in the context."
    }
  ];

  // 英文版药材药用部位拉丁名（用于检测与重排药典拉丁名语序，如 Pinelliae Rhizoma -> Rhizoma Pinelliae）
  const EN_HERB_PART_RE_SRC =
    "(?:Radix|Rhizoma|Herba|Folium|Flos|Fructus|Semen|Cortex|Pericarpium|Caulis|Lignum|Ramulus|Bulbus|Tuber|Spina|Stigma|Succus|Resina|Cornu|Concha|Periostracum|Carapax|Plastrum|Exocarpium|Calculus|Colla|Medulla|Massa|Squama|Thallus)";

  // 药典拉丁名倒序重排：如 "Pinelliae Rhizoma" -> "Rhizoma Pinelliae"、
  // "Glycyrrhizae Radix et Rhizoma" -> "Radix et Rhizoma Glycyrrhizae"
  function reorderHerbLatin(latin) {
    const raw = (latin || "").trim().replace(/\s+/g, " ");
    if (!raw) return { changed: false, fixed: raw };
    const twoPartRe = new RegExp(
      `^([A-Z][a-z]+(?:\\s+[A-Z]?[a-z]+)?)\\s+(${EN_HERB_PART_RE_SRC}\\s+et\\s+${EN_HERB_PART_RE_SRC})$`
    );
    const m2 = raw.match(twoPartRe);
    if (m2) {
      return { changed: true, fixed: `${m2[2]} ${m2[1]}` };
    }
    const onePartRe = new RegExp(
      `^([A-Z][a-z]+(?:\\s+[A-Z]?[a-z]+){0,2})\\s+(${EN_HERB_PART_RE_SRC})$`
    );
    const m1 = raw.match(onePartRe);
    if (m1) {
      return { changed: true, fixed: `${m1[2]} ${m1[1]}` };
    }
    return { changed: false, fixed: raw };
  }

  // 英文版独立药典拉丁名倒序识别（如 Keywords 或正文中单独出现的 Pinelliae Rhizoma）
  const EN_HERB_REVERSED_STANDALONE_RE = new RegExp(
    `\\b([A-Z][a-z]+(?:\\s+[A-Z]?[a-z]+){0,2})\\s+(${EN_HERB_PART_RE_SRC}(?:\\s+et\\s+${EN_HERB_PART_RE_SRC})?)\\b`,
    "g"
  );
  const EN_HERB_PART_ONLY_RE = new RegExp(`^${EN_HERB_PART_RE_SRC}$`);
  const EN_HERB_NON_LATIN_START = new Set([
    "The", "This", "That", "These", "Those", "In", "Of", "For", "With", "From",
    "And", "Or", "As", "To", "By", "On", "At", "A", "An", "Raw", "Processed",
    "Crude", "Dried", "Fresh", "Whole", "Chinese", "Herbal", "Medicinal",
    "Botanical", "Plant", "Root", "Leaf", "Flower", "Seed", "Fruit", "Bark",
    "Stem", "Powder", "Extract", "Decoction", "Table", "Figure", "Note",
    "Section", "Chapter", "Also", "Both", "Each", "Some", "Many", "Most",
    "Such", "Like", "Into", "Upon", "Over", "Under", "Using", "Used", "Other",
    "Another", "One", "Two", "Three", "Four", "Five", "First", "Second", "Third",
    "Modern", "Classical", "Traditional", "Common", "Single", "Mixed", "Pure"
  ]);
  function isLikelyReversedHerbLatin(prefix) {
    const tokens = (prefix || "").trim().split(/\s+/).filter(Boolean);
    if (!tokens.length || tokens.length > 3) return false;
    const first = tokens[0];
    if (EN_HERB_NON_LATIN_START.has(first)) return false;
    if (EN_HERB_PART_ONLY_RE.test(first)) return false;
    // 若包含非首词且首词不是拉丁属/种名，避免误伤 "Its rhizoma" 或 "Same Radix"
    if (tokens.some((t) => EN_HERB_NON_LATIN_START.has(t))) return false;
    return tokens.some((t) => /(?:ae|is|i|um|us|a|e)$/.test(t) && t.length >= 4);
  }

  // 英式 → 美式英语拼写映射表（Wolters Kluwer CMC 统一采用美式英语；排除 emphasis / synthesis 等美式合法名词）
  const EN_UK_TO_US_MAP = {
    standardise: "standardize",
    standardised: "standardized",
    standardising: "standardizing",
    standardisation: "standardization",
    analyse: "analyze",
    analysed: "analyzed",
    analysing: "analyzing",
    optimise: "optimize",
    optimised: "optimized",
    optimising: "optimizing",
    optimisation: "optimization",
    characterise: "characterize",
    characterised: "characterized",
    characterising: "characterizing",
    recognise: "recognize",
    recognised: "recognized",
    recognising: "recognizing",
    emphasise: "emphasize",
    emphasised: "emphasized",
    emphasising: "emphasizing",
    categorise: "categorize",
    categorised: "categorized",
    categorising: "categorizing",
    synthesise: "synthesize",
    synthesised: "synthesized",
    synthesising: "synthesizing",
    utilise: "utilize",
    utilised: "utilized",
    utilising: "utilizing",
    utilisation: "utilization",
    summarise: "summarize",
    summarised: "summarized",
    normalise: "normalize",
    normalised: "normalized",
    normalisation: "normalization",
    prioritise: "prioritize",
    prioritised: "prioritized",
    visualise: "visualize",
    visualised: "visualized",
    minimise: "minimize",
    minimised: "minimized",
    maximise: "maximize",
    maximised: "maximized",
    organise: "organize",
    organised: "organized",
    organising: "organizing",
    organisation: "organization",
    organisations: "organizations",
    centre: "center",
    centres: "centers",
    fibre: "fiber",
    fibres: "fibers",
    litre: "liter",
    litres: "liters",
    colour: "color",
    colours: "colors",
    flavour: "flavor",
    flavours: "flavors",
    behaviour: "behavior",
    behaviours: "behaviors",
    tumour: "tumor",
    tumours: "tumors",
    odour: "odor",
    odours: "odors",
    favour: "favor",
    favours: "favors",
    favourable: "favorable",
    liquorice: "licorice",
    judgement: "judgment",
    judgements: "judgments",
    oesophagus: "esophagus",
    oedema: "edema",
    anaemia: "anemia",
    diarrhoea: "diarrhea",
    haemorrhage: "hemorrhage",
    paediatric: "pediatric",
    paediatrics: "pediatrics",
    aetiology: "etiology",
    gynaecology: "gynecology",
    leukaemia: "leukemia",
    foetus: "fetus",
    foetal: "fetal",
    ageing: "aging",
    modelling: "modeling",
    labelling: "labeling",
    labelled: "labeled"
  };

  // 标准现代汉语拼音音节全表（小写、无声调，用于连写拼音逐字切分）
  const EN_PINYIN_SYLLABLES = new Set((
    "a ai an ang ao " +
    "ba bai ban bang bao bei ben beng bi bian biao bie bin bing bo bu " +
    "ca cai can cang cao ce cen ceng cha chai chan chang chao che chen cheng chi chong chou chu chua chuai chuan chuang chui chun chuo ci cong cou cu cuan cui cun cuo " +
    "da dai dan dang dao de dei den deng di dia dian diao die ding diu dong dou du duan dui dun duo " +
    "e ei en eng er " +
    "fa fan fang fei fen feng fo fou fu " +
    "ga gai gan gang gao ge gei gen geng gong gou gu gua guai guan guang gui gun guo " +
    "ha hai han hang hao he hei hen heng hong hou hu hua huai huan huang hui hun huo " +
    "ji jia jian jiang jiao jie jin jing jiong jiu ju juan jue jun " +
    "ka kai kan kang kao ke kei ken keng kong kou ku kua kuai kuan kuang kui kun kuo " +
    "la lai lan lang lao le lei leng li lia lian liang liao lie lin ling liu lo long lou lu luan lue lun luo lv " +
    "ma mai man mang mao me mei men meng mi mian miao mie min ming miu mo mou mu " +
    "na nai nan nang nao ne nei nen neng ni nian niang niao nie nin ning niu nong nou nu nuan nue nun nuo nv " +
    "o ou " +
    "pa pai pan pang pao pei pen peng pi pian piao pie pin ping po pou pu " +
    "qi qia qian qiang qiao qie qin qing qiong qiu qu quan que qun " +
    "ran rang rao re ren reng ri rong rou ru rua ruan rui run ruo " +
    "sa sai san sang sao se sen seng sha shai shan shang shao she shei shen sheng shi shou shu shua shuai shuan shuang shui shun shuo si song sou su suan sui sun suo " +
    "ta tai tan tang tao te tei teng ti tian tiao tie ting tong tou tu tuan tui tun tuo " +
    "wa wai wan wang wei wen weng wo wu " +
    "xi xia xian xiang xiao xie xin xing xiong xiu xu xuan xue xun " +
    "ya yan yang yao ye yi yin ying yo yong you yu yuan yue yun " +
    "za zai zan zang zao ze zei zen zeng zha zhai zhan zhang zhao zhe zhei zhen zheng zhi zhong zhou zhu zhua zhuai zhuan zhuang zhui zhun zhuo zi zong zou zu zuan zui zun zuo"
  ).split(/\s+/));

  function splitOnePinyinToken(lower, allowSplitSingle) {
    if (!lower) return null;
    if (!allowSplitSingle && EN_PINYIN_SYLLABLES.has(lower)) return [[lower]];
    const memo = new Map();
    function dfs(pos) {
      if (pos === lower.length) return [[]];
      if (memo.has(pos)) return memo.get(pos);
      const res = [];
      const maxLen = Math.min(6, lower.length - pos);
      for (let len = maxLen; len >= 1; len--) {
        const sub = lower.slice(pos, pos + len);
        if (!EN_PINYIN_SYLLABLES.has(sub)) continue;
        // 避免把单音节如 "ban" 无意义拆成 "ba" + "n"（n 不在表内），但也防止 "xian" 被过早贪婪拆完
        const tails = dfs(pos + len);
        for (const t of tails) {
          res.push([sub].concat(t));
          if (res.length >= 16) break;
        }
        if (res.length >= 16) break;
      }
      memo.set(pos, res);
      return res;
    }
    const all = dfs(0);
    return all.length ? all : null;
  }

  function titleCasePinyin(syl) {
    if (!syl) return syl;
    return syl.charAt(0).toUpperCase() + syl.slice(1).toLowerCase();
  }

  // 按汉字数 expectedCount 切分连写拼音（如 "Banxia", 2 -> "Ban Xia"；"Huangdi Neijing", 4 -> "Huang Di Nei Jing"）
  function splitPinyinSyllables(term, expectedCount) {
    const raw = (term || "").trim();
    if (!raw || !expectedCount || expectedCount <= 0) return null;
    const rawTokens = raw.split(/[\s\-]+/).filter(Boolean);
    if (!rawTokens.every((tk) => /^[A-Za-z]+$/.test(tk))) return null;

    // 已按字数分开：仅检查是否需首字母大写
    if (rawTokens.length === expectedCount) {
      const lowers = rawTokens.map((t) => t.toLowerCase());
      if (!lowers.every((l) => EN_PINYIN_SYLLABLES.has(l))) return null;
      return lowers.map(titleCasePinyin).join(" ");
    }
    // 词数多于汉字数则不处理（可能是英文短语而非拼音）
    if (rawTokens.length > expectedCount) return null;

    // 词数少于汉字数：对各 token 做带总数约束的回溯切分
    const perTokenChoices = [];
    for (const tk of rawTokens) {
      const low = tk.toLowerCase();
      const choices = splitOnePinyinToken(low, true);
      if (!choices) return null;
      // 仅保留合法候选；若 token 本身已是单音节，优先排在最前
      choices.sort((a, b) => a.length - b.length);
      perTokenChoices.push(choices);
    }

    let best = null;
    function solve(idx, acc) {
      if (best) return;
      if (idx === perTokenChoices.length) {
        if (acc.length === expectedCount) best = acc;
        return;
      }
      const remMin = perTokenChoices.length - idx - 1;
      for (const ch of perTokenChoices[idx]) {
        if (acc.length + ch.length + remMin > expectedCount) continue;
        // 已有 >=2 token 时尽量不拆开合法单音节 token 除非必需
        if (acc.length + ch.length > expectedCount) continue;
        solve(idx + 1, acc.concat(ch));
        if (best) return;
      }
    }
    solve(0, []);
    if (!best) return null;
    return best.map(titleCasePinyin).join(" ");
  }

  // 英文版药材拉丁名常见前缀、穴位代码与方剂拼音后缀（用于五类术语三语境校验）
  const EN_LATIN_HERB_PREFIXES =
    "(?:Radix|Rhizoma|Herba|Folium|Flos|Fructus|Semen|Cortex|Pericarpium|Caulis|Lignum|Ramulus|Bulbus|Tuber|Spina|Stigma|Succus|Resina|Poria|Ganoderma|Cordyceps|Cornu|Concha|Secretio|Faeces|Periostracum|Carapax|Plastrum|Gemma|Calculus|Colla|Massa|Medulla|Nidus|Ootheca|Squama|Thallus|Triticum|Ustilago|Exocarpium|Endothelium|Bile|Galla|Stamen|Receptaculum|Myrrha|Olibanum|Borneolum|Camphora|Moschus|Cinnabaris|Gypsum|Alumen|Sulfur|Talcum|Realgar|Natrii|Succinum|Magnetitum)";

  // 经络穴位国际代码（区分大小写，排除普通英文词如 in 5 / is 3；支持 EX-HN1 等经外奇穴）
  const EN_ACUPOINT_CODE_RE =
    /\b((?:LU|LI|ST|SP|HT|SI|BL|KI|KD|PC|TE|SJ|TB|GB|LR|LV|GV|DU|CV|RN)[\s-]?\d{1,2}|EX-(?:HN|CA|B|UE|LE)\d{1,2})\b/;

  // 常见方剂拼音尾字（仅在圆括号含中文时作为辅助识别）
  const EN_FORMULA_SUFFIX_RE =
    /\b(?:Tang|Wan|San|Yin|Gao|Jian|Dan|Pian|Fang|Ji|Lu|Jiu|Cha)\s*$/i;

  // 自动载入全量编辑部知识库（kb_data.js：4,955 条，浏览器通过 <script src="kb_data.js"> 注入，Node 测试自动 require）
  if (!root.CMC_KB && typeof require === "function") {
    try {
      require("./kb_data.js");
    } catch (_) {}
  }

  function buildGlossaryFromKB(kb) {
    const out = { books: {}, herbs: {}, formulas: {}, acupoints: {}, persons: {}, terms: {}, meta: (kb && kb.meta) || {} };
    if (!kb) return out;
    for (const [zh, arr] of Object.entries(kb.books || {})) {
      out.books[zh] = { pinyin: arr[0], en: arr[1], src: arr[2] || "", author: arr[3] || "" };
    }
    for (const [zh, arr] of Object.entries(kb.herbs || {})) {
      out.herbs[zh] = { pinyin: arr[0], latin: arr[1], src: arr[2] || "" };
    }
    for (const [zh, arr] of Object.entries(kb.formulas || {})) {
      out.formulas[zh] = { pinyin: arr[0], en: arr[1], src: arr[2] || "" };
    }
    for (const [zh, arr] of Object.entries(kb.acupoints || {})) {
      out.acupoints[zh] = { pinyin: arr[0], code: arr[1], src: arr[2] || "" };
    }
    for (const [zh, arr] of Object.entries(kb.persons || {})) {
      out.persons[zh] = { pinyin: arr[0], era: arr[1] || "", src: arr[2] || "" };
    }
    for (const [zh, arr] of Object.entries(kb.terms || {})) {
      out.terms[zh] = { pinyin: arr[0], en: arr[1], src: arr[2] || "" };
    }
    return out;
  }

  const EN_STANDARD_GLOSSARY = buildGlossaryFromKB(root.CMC_KB);

  // awesome-paper-proofreading Category B: 高置信度学术/医学拼写错误（CRITICAL 自动修订）
  const EN_COMMON_TYPOS = {
    lastest: "latest",
    recieve: "receive",
    recieved: "received",
    occured: "occurred",
    occuring: "occurring",
    seperate: "separate",
    seperated: "separated",
    definately: "definitely",
    untill: "until",
    thier: "their",
    teh: "the",
    achive: "achieve",
    achived: "achieved",
    anaylsis: "analysis",
    anaylze: "analyze",
    comparision: "comparison",
    evalution: "evaluation",
    performace: "performance",
    algoritm: "algorithm",
    medecine: "medicine",
    traditonal: "traditional",
    tradtional: "traditional",
    clinicial: "clinical",
    pharmacologial: "pharmacological",
    treatement: "treatment",
    sympton: "symptom",
    symptons: "symptoms",
    patinet: "patient",
    patinets: "patients",
    acupunture: "acupuncture",
    moxibusion: "moxibustion",
    decotion: "decoction",
    presciption: "prescription",
    meridan: "meridian",
    effecacy: "efficacy",
    toxicitiy: "toxicity",
    consistant: "consistent",
    independant: "independent",
    refered: "referred",
    neccessary: "necessary",
    enviroment: "environment",
    literture: "literature",
    manuscipt: "manuscript",
    pubished: "published",
    reseach: "research",
    developement: "development",
    differnt: "different",
    importnat: "important",
    infromation: "information",
    relevent: "relevant",
    usefull: "useful",
    succesful: "successful",
    efect: "effect",
    efects: "effects",
    beween: "between",
    throught: "through",
    studys: "studies",
    formular: "formula",
    pharmacopeia: "pharmacopoeia",
    idenfied: "identified",
    charaterized: "characterized",
    signficant: "significant",
    signficantly: "significantly",
    conclution: "conclusion",
    discusion: "discussion",
    introdution: "introduction",
    referneces: "references"
  };

  // awesome-paper-proofreading Category B: et al. 后误接第三人称单数动词（MAJOR 自动修订）
  const EN_ET_AL_SINGULAR_VERBS = {
    proposes: "propose", shows: "show", demonstrates: "demonstrate", suggests: "suggest",
    reports: "report", finds: "find", describes: "describe", argues: "argue", notes: "note",
    states: "state", presents: "present", uses: "use", employs: "employ", compares: "compare",
    examines: "examine", investigates: "investigate", analyzes: "analyze", analyses: "analyze",
    evaluates: "evaluate", confirms: "confirm", reveals: "reveal", indicates: "indicate",
    concludes: "conclude", claims: "claim", observes: "observe", provides: "provide",
    offers: "offer", introduces: "introduce", develops: "develop", applies: "apply",
    reviews: "review", has: "have", was: "were", is: "are"
  };

  // awesome-paper-proofreading Category I Rule 2: -ly 副词白名单（禁接连字符，如 tightly-coupled -> tightly coupled）
  const EN_LY_ADVERB_WHITELIST = [
    "widely", "highly", "commonly", "frequently", "traditionally", "clinically", "newly",
    "recently", "previously", "poorly", "closely", "tightly", "loosely", "strongly",
    "weakly", "largely", "mainly", "mostly", "partially", "fully", "completely", "directly",
    "indirectly", "locally", "globally", "rapidly", "slowly", "significantly", "substantially",
    "markedly", "moderately", "mildly", "severely", "chronically", "acutely", "orally",
    "topically", "systemically", "chemically", "pharmacologically", "biologically",
    "structurally", "functionally", "statistically", "empirically", "historically",
    "culturally", "conceptually", "theoretically", "experimentally", "scientifically",
    "jointly", "mutually", "independently", "consistently", "extensively", "exclusively",
    "predominantly", "primarily", "originally", "initially", "ultimately", "effectively",
    "efficiently", "accurately", "precisely", "properly", "appropriately", "inappropriately",
    "adequately", "insufficiently", "excessively", "potentially", "possibly", "relatively",
    "comparatively", "increasingly", "decreasingly", "correspondingly", "respectively",
    "commonly", "broadly", "deeply", "heavily", "lightly", "newly", "readily", "sharply"
  ];

  // awesome-paper-proofreading Category A/B: 冗余表达与 AI 腔提示（仅 STYLE 批注，绝不自动替换）
  const EN_STYLE_CLICHES = [
    { pattern: /\bin order to\b/gi, suggest: "to", message: "学术简洁表达：建议将 “in order to” 精简为 “to”。" },
    { pattern: /\bdue to the fact that\b/gi, suggest: "because", message: "学术简洁表达：建议将 “due to the fact that” 精简为 “because”。" },
    { pattern: /\bit is worth noting that\b/gi, suggest: "删除冗余过渡语", message: "学术简洁表达：“it is worth noting that” 属冗余表达，建议删除并直接陈述核心信息。" },
    { pattern: /\bit can be seen that\b/gi, suggest: "直接陈述观察结果", message: "学术简洁表达：“it can be seen that” 属冗余表达，建议删除并直接陈述结论。" },
    { pattern: /\bplay(?:s|ed)? a (?:crucial|vital|pivotal) role in\b/gi, suggest: "改用更具体的动词（避免 AI 腔）", message: "AI 写作腔提示：“play a crucial/vital/pivotal role in” 为高频套语，建议改用更精准的动词表达。" },
    { pattern: /\bdelve(?:s|d|ing)? into\b/gi, suggest: "examine / analyze", message: "AI 写作腔提示：“delve into” 属典型 AI 偏好词，建议改为 “examine” 或 “analyze”。" },
    { pattern: /\ba myriad of\b/gi, suggest: "many / diverse", message: "AI 写作腔提示：“a myriad of” 较浮夸，建议改为 “many” 或 “diverse”。" },
    { pattern: /\btapestry of\b/gi, suggest: "改用客观学术表述", message: "AI 写作腔提示：“tapestry of” 为典型 AI 比喻套语，建议改用平实学术语言。" },
    { pattern: /\btestament to\b/gi, suggest: "evidence of", message: "AI 写作腔提示：“testament to” 偏修辞化，建议改为 “evidence of”。" },
    { pattern: /\bneedless to say\b/gi, suggest: "删除口语赘语", message: "学术文风提示：“needless to say” 偏口语化，建议删除。" },
    { pattern: /\bas a matter of fact\b/gi, suggest: "删除冗余短语", message: "学术文风提示：“as a matter of fact” 属冗余短语，建议删除。" }
  ];

  // 英文版中医药术语提示规则（(Note N) 位置已升级为 scanEnPunctAndCitations 自动修订）
  const EN_TERM_RULES = [
    {
      pattern:
        /\b(?:(?:tonify|tonifying|nourish|nourishing|warm|warming|clear|clearing|disperse|dispersing|regulate|regulating|strengthen|strengthening|invigorate|invigorating|benefit|benefiting|deficiency\s+of|qi\s+of|yin\s+of|yang\s+of|essence\s+of|meridian\s+of|channel\s+of|zang-?fu|spleen\s+and|liver\s+and|heart\s+and)\s+(?:the\s+)?(lungs|kidneys)|(lungs|kidneys)\s+(?:qi|yin|yang|essence|deficiency|meridian|channel)|the\s+(lungs|kidneys))\b/gi,
      action: "comment",
      message:
        "英文刊术语规范：中医意义上的“肺、肾”一律不加 s（the lung / the kidney）；西医解剖学意义才加 s（the lungs / the kidneys）。请按语境核对。"
    }
  ];

  // 编辑部 Word 编校标准版式参数（中文实测自《岁时与辟疫（排版）.docx》；英文实测自《clean-LI_Lan_A_LL_v7_guo_副本.docx》）
  const SPECS = {
    zh: {
      name: "《中医药文化》（中文版 · Word 编校标准版式）",
      asciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 10.5,             // 实测正文：宋体五号 10.5 pt (sz=21)
      bodyLineSpacing: 360,         // 实测 Normal 样式：1.5 倍行距 (line=360 auto)
      zhTitleEastAsia: "宋体",
      zhTitleSizePt: 22,            // 实测 p0：宋体二号 22 pt (sz=44) 加粗居中
      zhAuthorEastAsia: "黑体",
      zhAuthorSizePt: 12,           // 实测 p1：黑体小四 12 pt (继承 Normal sz=24) 常规居中
      zhAffilSizePt: 12,            // 实测 p2-p3：宋体小四 12 pt (继承 Normal sz=24) 常规居中
      zhAbstractEastAsia: "宋体",
      zhAbstractLabelSizePt: 10,    // 摘要标签与正文统一为宋体 10 pt (sz=20)，标签加粗、正文常规，消除字号框空白
      zhAbstractSizePt: 10,         // 实测 p4：摘要正文 宋体 10 pt (sz=20) 常规，首行缩进 2 字符
      zhMetaSizePt: 10,             // 实测 p5-p7：关键词/DOI/中图分类号 宋体 10 pt (sz=20)，首行缩进 2 字符
      enTitleSizePt: 17,            // 实测 p10：Times New Roman 17 pt (sz=34) 加粗居中
      enAuthorSizePt: 12,           // 实测 p11：Times New Roman 12 pt (继承 Normal sz=24) 居中
      enAffilSizePt: 10.5,          // 实测 p12-p13：Times New Roman 五号 10.5 pt (sz=21) 居中
      enAbstractSizePt: 10,         // 实测 p14-p15：【Abstract】/【Keywords】 TNR 10 pt (sz=20)，标签加粗，首行缩进 2 字符
      h1EastAsia: "黑体",
      h1SizePt: 12,                 // 实测 p18/style[2]：黑体小四 12 pt (sz=24) 加粗左对齐
      h2EastAsia: "楷体",
      h2SizePt: 10.5,               // 实测 p24/style[51]：楷体五号 10.5 pt (sz=21) 加粗左对齐
      h3EastAsia: "宋体",
      h3SizePt: 10.5,               // 实测 style[45]：宋体五号 10.5 pt，首行缩进 2 字符
      tableCaptionEastAsia: "宋体",
      figureCaptionEastAsia: "楷体",
      captionSizePt: 10.5,          // 实测 p20：表题五号 10.5 pt (sz=21) 居中；图题楷体五号居中
      tableCellSizePt: 10.5,        // 实测表格：宋体五号 10.5 pt (sz=21)，表头行加粗
      backHeadingEastAsia: "黑体",
      backHeadingSizePt: 12,        // 实测 p61：作者贡献度声明/GenAI标题 黑体小四 12 pt (sz=24)
      backBodyEastAsia: "宋体",
      backBodySizePt: 10.5,         // 实测 p62-p63：声明正文 宋体五号 10.5 pt (sz=21)，首行缩进 2 字符
      refHeadingSizePt: 12,         // 实测 endnotes id=0 首段“参考文献”：黑体小四 12 pt (sz=24)
      refSizePt: 10.5,              // 实测 endnotes 条目：宋体五号 10.5 pt (sz=21)
      footnoteSizePt: 9,            // 实测 footnotes：宋体小五 9 pt (sz=18)，首行缩进 1 字符 (180 twips)
      tableTopPt: 1.5,              // 实测 tblBorders top/bottom sz=12 (1.5 pt)
      tableMidPt: 0.75,
      tableBottomPt: 1.5,
      cols: 1,
      pgSz: { w: 11906, h: 16838 }, // 实测 sectPr：标准 A4 (21.00 x 29.70 cm)
      pgMar: { top: 1247, bottom: 1247, left: 794, right: 794, header: 851, footer: 992, gutter: 0 } // 上下 2.20 cm，左右 1.40 cm
    },
    en: {
      name: "Chinese Medicine and Culture (英文版 · Word 编校标准版式)",
      asciiFont: "Times New Roman",
      headingAsciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 12,          // 实测参考 Word：Times New Roman 12 pt（sz=24）
      bodyLineSpacing: 360,    // 实测参考 Word：1.5 倍行距（line=360 auto）
      bodyIndentTwips: 480,    // 实测参考 Word：正文与 Notes 首行缩进 2 字符（480 twips）
      bodyIndentChars: 200,
      titleSizePt: 12,         // 实测参考 Word：12 pt 加粗居中
      titleJc: "center",
      zhSubtitleSizePt: 12,
      authorSizePt: 12,
      affilSizePt: 12,
      abstractSizePt: 12,
      abstractShading: null,   // 无灰底填充，纯白背景
      h1SizePt: 12,            // 实测参考 Word：12 pt 加粗纯黑
      h1Color: "000000",
      h2SizePt: 12,
      h2Color: "000000",
      h3SizePt: 12,
      h3Color: "000000",
      notesHeadingSizePt: 12,
      notesHeadingColor: "000000",
      noteSizePt: 12,
      noteIndentTwips: 480,
      backHeadingSizePt: 12,
      backHeadingColor: "000000",
      backBodySizePt: 12,
      captionSizePt: 12,       // 图题表题 12 pt
      tableCellSizePt: 10.5,   // 表格内 10.5 pt 保证宽表可读
      refSizePt: 12,           // 实测参考 Word endnotes.xml：Times New Roman 12 pt
      refHangingTwips: 0,
      footnoteSizePt: 10.5,
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      cols: 1,                 // A4 单栏 Word 编校标准版式
      pgSz: { w: 11906, h: 16838 }, // A4 21.00 x 29.70 cm
      pgMar: { top: 1440, bottom: 1440, left: 1797, right: 1797, header: 708, footer: 708, gutter: 0 }
    }
  };

  function getSpec(edition) {
    return SPECS[edition];
  }

  function buildProtectedMask(text) {
    const mask = new Array(text.length).fill(false);
    for (const pat of PROTECT_PATTERNS) {
      pat.lastIndex = 0;
      let m;
      while ((m = pat.exec(text)) !== null) {
        for (let i = m.index; i < m.index + m[0].length; i++) {
          mask[i] = true;
        }
        if (m.index === pat.lastIndex) pat.lastIndex++;
      }
    }
    return mask;
  }

  function neighborHasCJK(text, idx, win) {
    const start = Math.max(0, idx - win);
    const end = Math.min(text.length, idx + win + 1);
    const snippet = text.slice(start, idx) + text.slice(idx + 1, end);
    return CJK_RE.test(snippet);
  }

  function shouldSkipPunctPara(text) {
    const s = text.trim();
    if (!s) return true;
    const cjk = (s.match(CJK_GLOBAL_RE) || []).length;
    const latin = (s.match(LATIN_GLOBAL_RE) || []).length;
    if (cjk === 0) return true;
    if (latin > cjk * 4 && !/^(摘|关键|图|表)/.test(s)) return true;
    return false;
  }

  function countChineseWords(text) {
    const cjk = (text.match(CJK_GLOBAL_RE) || []).length;
    const words = (text.match(/[A-Za-z0-9]+/g) || []).length;
    return cjk + words;
  }

  function detectHeadingLevel(text, edition) {
    const s = text.trim();
    if (!s || s.length > 80) return null;
    if (edition === "zh") {
      if (/^[一二三四五六七八九十]+、/.test(s)) return "h1";
      if (/^（[一二三四五六七八九十]+）/.test(s)) return "h2";
      if (/^\d+[.．]\s*[^\d]/.test(s)) return "h3";
      return null;
    }
    if (/^\d+\.\d+\.\d+\s+/.test(s)) return "h3";
    if (/^\d+\.\d+\s+/.test(s)) return "h2";
    if (/^\d+\.?\s+[A-Z]/.test(s) && s.split(/\s+/).length <= 16) return "h1";
    return null;
  }

  root.CMC_RULES = {
    CJK_RE,
    CJK_GLOBAL_RE,
    LATIN_GLOBAL_RE,
    FW_ALNUM_RE,
    EN_HERB_PART_RE_SRC,
    EN_HERB_REVERSED_STANDALONE_RE,
    isLikelyReversedHerbLatin,
    EN_UK_TO_US_MAP,
    reorderHerbLatin,
    EN_PINYIN_SYLLABLES,
    splitPinyinSyllables,
    EN_LATIN_HERB_PREFIXES,
    EN_ACUPOINT_CODE_RE,
    EN_FORMULA_SUFFIX_RE,
    ZH_CONFUSABLE_RULES,
    ZH_REDLINE_RULES,
    EN_TERM_RULES,
    EN_REDLINE_RULES,
    EN_STANDARD_GLOSSARY,
    EN_COMMON_TYPOS,
    EN_ET_AL_SINGULAR_VERBS,
    EN_LY_ADVERB_WHITELIST,
    EN_STYLE_CLICHES,
    SPECS,
    getSpec,
    buildProtectedMask,
    neighborHasCJK,
    shouldSkipPunctPara,
    countChineseWords,
    detectHeadingLevel
  };
})(typeof window !== "undefined" ? window : globalThis);
