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

  // 基于本刊 94 篇英文已刊论文 +《中国药典》+ WHO/国标整理的标准译名库（207 条）
  const EN_STANDARD_GLOSSARY = {
    "books": {
      "黄帝内经": {
        "pinyin": "Huang Di Nei Jing",
        "en": "The Yellow Emperor's Inner Classic"
      },
      "素问": {
        "pinyin": "Su Wen",
        "en": "Basic Questions"
      },
      "灵枢": {
        "pinyin": "Ling Shu",
        "en": "The Spiritual Pivot"
      },
      "内经": {
        "pinyin": "Nei Jing",
        "en": "The Inner Classic"
      },
      "难经": {
        "pinyin": "Nan Jing",
        "en": "The Classic of Difficult Issues"
      },
      "伤寒论": {
        "pinyin": "Shang Han Lun",
        "en": "Treatise on Cold Damage"
      },
      "金匮要略": {
        "pinyin": "Jin Gui Yao Lue",
        "en": "Essentials from the Golden Cabinet"
      },
      "神农本草经": {
        "pinyin": "Shen Nong Ben Cao Jing",
        "en": "The Divine Farmer's Classic of Materia Medica"
      },
      "本草纲目": {
        "pinyin": "Ben Cao Gang Mu",
        "en": "The Grand Compendium of Materia Medica"
      },
      "本草经集注": {
        "pinyin": "Ben Cao Jing Ji Zhu",
        "en": "Collective Commentaries on the Classic of Materia Medica"
      },
      "新修本草": {
        "pinyin": "Xin Xiu Ben Cao",
        "en": "Newly Revised Materia Medica"
      },
      "本草拾遗": {
        "pinyin": "Ben Cao Shi Yi",
        "en": "Supplements to Materia Medica"
      },
      "证类本草": {
        "pinyin": "Zheng Lei Ben Cao",
        "en": "Classified Materia Medica"
      },
      "肘后备急方": {
        "pinyin": "Zhou Hou Bei Ji Fang",
        "en": "Emergency Formulas to Keep up One's Sleeve"
      },
      "备急千金要方": {
        "pinyin": "Bei Ji Qian Jin Yao Fang",
        "en": "Important Formulas Worth a Thousand Gold Pieces for Emergencies"
      },
      "千金翼方": {
        "pinyin": "Qian Jin Yi Fang",
        "en": "Supplement to Important Formulas Worth a Thousand Gold Pieces"
      },
      "千金方": {
        "pinyin": "Qian Jin Fang",
        "en": "Important Formulas Worth a Thousand Gold Pieces"
      },
      "外台秘要": {
        "pinyin": "Wai Tai Mi Yao",
        "en": "Arcane Essentials from the Imperial Library"
      },
      "圣济总录": {
        "pinyin": "Sheng Ji Zong Lu",
        "en": "Comprehensive Recording of Divine Assistance"
      },
      "五十二病方": {
        "pinyin": "Wu Shi Er Bing Fang",
        "en": "Formulas for Fifty-two Diseases"
      },
      "脉经": {
        "pinyin": "Mai Jing",
        "en": "The Pulse Classic"
      },
      "诸病源候论": {
        "pinyin": "Zhu Bing Yuan Hou Lun",
        "en": "Treatise on the Origins and Manifestations of Various Diseases"
      },
      "针灸甲乙经": {
        "pinyin": "Zhen Jiu Jia Yi Jing",
        "en": "The A-B Classic of Acupuncture and Moxibustion"
      },
      "温病条辨": {
        "pinyin": "Wen Bing Tiao Bian",
        "en": "Systematized Identification of Warm Diseases"
      },
      "医宗金鉴": {
        "pinyin": "Yi Zong Jin Jian",
        "en": "Golden Mirror of the Medical Tradition"
      },
      "医林改错": {
        "pinyin": "Yi Lin Gai Cuo",
        "en": "Correction of Errors in Medical Classics"
      },
      "景岳全书": {
        "pinyin": "Jing Yue Quan Shu",
        "en": "The Complete Works of Jingyue"
      },
      "饮膳正要": {
        "pinyin": "Yin Shan Zheng Yao",
        "en": "Principles of Correct Diet"
      },
      "妇人大全良方": {
        "pinyin": "Fu Ren Da Quan Liang Fang",
        "en": "The Complete Compendium of Fine Formulas for Women"
      },
      "回回药方": {
        "pinyin": "Hui Hui Yao Fang",
        "en": "Medicinal Formulas of the Hui People"
      },
      "辅行诀脏腑用药法要": {
        "pinyin": "Fu Xing Jue Zang Fu Yong Yao Fa Yao",
        "en": "The Guideline to Use Medicines for Zang-fu"
      },
      "医学入门": {
        "pinyin": "Yi Xue Ru Men",
        "en": "Introduction to Medicine"
      },
      "寿世保元": {
        "pinyin": "Shou Shi Bao Yuan",
        "en": "Prolonging Life and Preserving the Origin"
      },
      "脾胃论": {
        "pinyin": "Pi Wei Lun",
        "en": "Treatise on the Spleen and Stomach"
      },
      "丹溪心法": {
        "pinyin": "Dan Xi Xin Fa",
        "en": "Danxi's Mastery of Medicine"
      },
      "类经": {
        "pinyin": "Lei Jing",
        "en": "Classified Classic"
      },
      "洗冤集录": {
        "pinyin": "Xi Yuan Ji Lu",
        "en": "Collected Cases of Injustice Rectified"
      },
      "雷公炮炙论": {
        "pinyin": "Lei Gong Pao Zhi Lun",
        "en": "Master Lei's Discourse on Medicinal Processing"
      },
      "炮炙大法": {
        "pinyin": "Pao Zhi Da Fa",
        "en": "Great Compendium of Medicinal Processing"
      },
      "本草纲目拾遗": {
        "pinyin": "Ben Cao Gang Mu Shi Yi",
        "en": "Supplement to The Grand Compendium of Materia Medica"
      },
      "温热论": {
        "pinyin": "Wen Re Lun",
        "en": "Treatise on Warm-Heat Diseases"
      },
      "临证指南医案": {
        "pinyin": "Lin Zheng Zhi Nan Yi An",
        "en": "Case Records as a Guide to Clinical Practice"
      },
      "史记": {
        "pinyin": "Shi Ji",
        "en": "The Records of the Grand Historian"
      },
      "礼记": {
        "pinyin": "Li Ji",
        "en": "The Book of Rites"
      },
      "医心方": {
        "pinyin": "Yi Xin Fang",
        "en": "Formulas from the Heart of Medicine"
      }
    },
    "herbs": {
      "半夏": {
        "pinyin": "Ban Xia",
        "latin": "Rhizoma Pinelliae"
      },
      "麻黄": {
        "pinyin": "Ma Huang",
        "latin": "Herba Ephedrae"
      },
      "番泻叶": {
        "pinyin": "Fan Xie Ye",
        "latin": "Folium Sennae"
      },
      "人参": {
        "pinyin": "Ren Shen",
        "latin": "Radix et Rhizoma Ginseng"
      },
      "黄芪": {
        "pinyin": "Huang Qi",
        "latin": "Radix Astragali"
      },
      "甘草": {
        "pinyin": "Gan Cao",
        "latin": "Radix et Rhizoma Glycyrrhizae"
      },
      "当归": {
        "pinyin": "Dang Gui",
        "latin": "Radix Angelicae Sinensis"
      },
      "茯苓": {
        "pinyin": "Fu Ling",
        "latin": "Poria"
      },
      "白术": {
        "pinyin": "Bai Zhu",
        "latin": "Rhizoma Atractylodis Macrocephalae"
      },
      "川芎": {
        "pinyin": "Chuan Xiong",
        "latin": "Rhizoma Chuanxiong"
      },
      "白芍": {
        "pinyin": "Bai Shao",
        "latin": "Radix Paeoniae Alba"
      },
      "赤芍": {
        "pinyin": "Chi Shao",
        "latin": "Radix Paeoniae Rubra"
      },
      "熟地黄": {
        "pinyin": "Shu Di Huang",
        "latin": "Radix Rehmanniae Praeparata"
      },
      "生地黄": {
        "pinyin": "Sheng Di Huang",
        "latin": "Radix Rehmanniae"
      },
      "黄连": {
        "pinyin": "Huang Lian",
        "latin": "Rhizoma Coptidis"
      },
      "黄芩": {
        "pinyin": "Huang Qin",
        "latin": "Radix Scutellariae"
      },
      "黄柏": {
        "pinyin": "Huang Bai",
        "latin": "Cortex Phellodendri Chinensis"
      },
      "大黄": {
        "pinyin": "Da Huang",
        "latin": "Radix et Rhizoma Rhei"
      },
      "附子": {
        "pinyin": "Fu Zi",
        "latin": "Radix Aconiti Lateralis Praeparata"
      },
      "干姜": {
        "pinyin": "Gan Jiang",
        "latin": "Rhizoma Zingiberis"
      },
      "生姜": {
        "pinyin": "Sheng Jiang",
        "latin": "Rhizoma Zingiberis Recens"
      },
      "肉桂": {
        "pinyin": "Rou Gui",
        "latin": "Cortex Cinnamomi"
      },
      "桂枝": {
        "pinyin": "Gui Zhi",
        "latin": "Ramulus Cinnamomi"
      },
      "柴胡": {
        "pinyin": "Chai Hu",
        "latin": "Radix Bupleuri"
      },
      "升麻": {
        "pinyin": "Sheng Ma",
        "latin": "Rhizoma Cimicifugae"
      },
      "葛根": {
        "pinyin": "Ge Gen",
        "latin": "Radix Puerariae Lobatae"
      },
      "陈皮": {
        "pinyin": "Chen Pi",
        "latin": "Pericarpium Citri Reticulatae"
      },
      "青皮": {
        "pinyin": "Qing Pi",
        "latin": "Pericarpium Citri Reticulatae Viride"
      },
      "枳实": {
        "pinyin": "Zhi Shi",
        "latin": "Fructus Aurantii Immaturus"
      },
      "厚朴": {
        "pinyin": "Hou Po",
        "latin": "Cortex Magnoliae Officinalis"
      },
      "苍术": {
        "pinyin": "Cang Zhu",
        "latin": "Rhizoma Atractylodis"
      },
      "藿香": {
        "pinyin": "Huo Xiang",
        "latin": "Herba Pogostemonis"
      },
      "砂仁": {
        "pinyin": "Sha Ren",
        "latin": "Fructus Amomi"
      },
      "木香": {
        "pinyin": "Mu Xiang",
        "latin": "Radix Aucklandiae"
      },
      "香附": {
        "pinyin": "Xiang Fu",
        "latin": "Rhizoma Cyperi"
      },
      "丹参": {
        "pinyin": "Dan Shen",
        "latin": "Radix et Rhizoma Salviae Miltiorrhizae"
      },
      "桃仁": {
        "pinyin": "Tao Ren",
        "latin": "Semen Persicae"
      },
      "红花": {
        "pinyin": "Hong Hua",
        "latin": "Flos Carthami"
      },
      "三七": {
        "pinyin": "San Qi",
        "latin": "Radix et Rhizoma Notoginseng"
      },
      "益母草": {
        "pinyin": "Yi Mu Cao",
        "latin": "Herba Leonuri"
      },
      "牛膝": {
        "pinyin": "Niu Xi",
        "latin": "Radix Achyranthis Bidentatae"
      },
      "郁金": {
        "pinyin": "Yu Jin",
        "latin": "Radix Curcumae"
      },
      "延胡索": {
        "pinyin": "Yan Hu Suo",
        "latin": "Rhizoma Corydalis"
      },
      "桔梗": {
        "pinyin": "Jie Geng",
        "latin": "Radix Platycodonis"
      },
      "苦杏仁": {
        "pinyin": "Ku Xing Ren",
        "latin": "Semen Armeniacae Amarum"
      },
      "川贝母": {
        "pinyin": "Chuan Bei Mu",
        "latin": "Bulbus Fritillariae Cirrhosae"
      },
      "瓜蒌": {
        "pinyin": "Gua Lou",
        "latin": "Fructus Trichosanthis"
      },
      "天南星": {
        "pinyin": "Tian Nan Xing",
        "latin": "Rhizoma Arisaematis"
      },
      "远志": {
        "pinyin": "Yuan Zhi",
        "latin": "Radix Polygalae"
      },
      "酸枣仁": {
        "pinyin": "Suan Zao Ren",
        "latin": "Semen Ziziphi Spinosae"
      },
      "朱砂": {
        "pinyin": "Zhu Sha",
        "latin": "Cinnabaris"
      },
      "麝香": {
        "pinyin": "She Xiang",
        "latin": "Moschus"
      },
      "沉香": {
        "pinyin": "Chen Xiang",
        "latin": "Lignum Aquilariae Resinatum"
      },
      "乳香": {
        "pinyin": "Ru Xiang",
        "latin": "Olibanum"
      },
      "没药": {
        "pinyin": "Mo Yao",
        "latin": "Myrrha"
      },
      "丁香": {
        "pinyin": "Ding Xiang",
        "latin": "Flos Caryophylli"
      },
      "檀香": {
        "pinyin": "Tan Xiang",
        "latin": "Lignum Santali Albi"
      },
      "冰片": {
        "pinyin": "Bing Pian",
        "latin": "Borneolum Syntheticum"
      },
      "牛黄": {
        "pinyin": "Niu Huang",
        "latin": "Calculus Bovis"
      },
      "石膏": {
        "pinyin": "Shi Gao",
        "latin": "Gypsum Fibrosum"
      },
      "知母": {
        "pinyin": "Zhi Mu",
        "latin": "Rhizoma Anemarrhenae"
      },
      "栀子": {
        "pinyin": "Zhi Zi",
        "latin": "Fructus Gardeniae"
      },
      "金银花": {
        "pinyin": "Jin Yin Hua",
        "latin": "Flos Lonicerae Japonicae"
      },
      "连翘": {
        "pinyin": "Lian Qiao",
        "latin": "Fructus Forsythiae"
      },
      "板蓝根": {
        "pinyin": "Ban Lan Gen",
        "latin": "Radix Isatidis"
      },
      "青蒿": {
        "pinyin": "Qing Hao",
        "latin": "Herba Artemisiae Annuae"
      },
      "茵陈": {
        "pinyin": "Yin Chen",
        "latin": "Herba Artemisiae Scopariae"
      },
      "泽泻": {
        "pinyin": "Ze Xie",
        "latin": "Rhizoma Alismatis"
      },
      "薏苡仁": {
        "pinyin": "Yi Yi Ren",
        "latin": "Semen Coicis"
      },
      "车前子": {
        "pinyin": "Che Qian Zi",
        "latin": "Semen Plantaginis"
      },
      "滑石": {
        "pinyin": "Hua Shi",
        "latin": "Talcum"
      },
      "山药": {
        "pinyin": "Shan Yao",
        "latin": "Rhizoma Dioscoreae"
      },
      "大枣": {
        "pinyin": "Da Zao",
        "latin": "Fructus Jujubae"
      },
      "枸杞子": {
        "pinyin": "Gou Qi Zi",
        "latin": "Fructus Lycii"
      },
      "麦冬": {
        "pinyin": "Mai Dong",
        "latin": "Radix Ophiopogonis"
      },
      "天冬": {
        "pinyin": "Tian Dong",
        "latin": "Radix Asparagi"
      },
      "玄参": {
        "pinyin": "Xuan Shen",
        "latin": "Radix Scrophulariae"
      },
      "牡丹皮": {
        "pinyin": "Mu Dan Pi",
        "latin": "Cortex Moutan"
      },
      "阿胶": {
        "pinyin": "E Jiao",
        "latin": "Colla Corii Asini"
      },
      "山楂": {
        "pinyin": "Shan Zha",
        "latin": "Fructus Crataegi"
      },
      "神曲": {
        "pinyin": "Shen Qu",
        "latin": "Massa Medicata Fermentata"
      },
      "槟榔": {
        "pinyin": "Bing Lang",
        "latin": "Semen Arecae"
      },
      "吴茱萸": {
        "pinyin": "Wu Zhu Yu",
        "latin": "Fructus Euodiae"
      },
      "细辛": {
        "pinyin": "Xi Xin",
        "latin": "Radix et Rhizoma Asari"
      },
      "防风": {
        "pinyin": "Fang Feng",
        "latin": "Radix Saposhnikoviae"
      },
      "荆芥": {
        "pinyin": "Jing Jie",
        "latin": "Herba Schizonepetae"
      },
      "薄荷": {
        "pinyin": "Bo He",
        "latin": "Herba Menthae"
      },
      "菊花": {
        "pinyin": "Ju Hua",
        "latin": "Flos Chrysanthemi"
      },
      "桑叶": {
        "pinyin": "Sang Ye",
        "latin": "Folium Mori"
      },
      "钩藤": {
        "pinyin": "Gou Teng",
        "latin": "Ramulus Uncariae cum Uncis"
      },
      "天麻": {
        "pinyin": "Tian Ma",
        "latin": "Rhizoma Gastrodiae"
      },
      "五味子": {
        "pinyin": "Wu Wei Zi",
        "latin": "Fructus Schisandrae Chinensis"
      },
      "山茱萸": {
        "pinyin": "Shan Zhu Yu",
        "latin": "Fructus Corni"
      },
      "杜仲": {
        "pinyin": "Du Zhong",
        "latin": "Cortex Eucommiae"
      },
      "淫羊藿": {
        "pinyin": "Yin Yang Huo",
        "latin": "Herba Epimedii"
      },
      "冬虫夏草": {
        "pinyin": "Dong Chong Xia Cao",
        "latin": "Cordyceps"
      },
      "鹿茸": {
        "pinyin": "Lu Rong",
        "latin": "Cornu Cervi Pantotrichum"
      },
      "土茯苓": {
        "pinyin": "Tu Fu Ling",
        "latin": "Rhizoma Smilacis Glabrae"
      },
      "益智仁": {
        "pinyin": "Yi Zhi Ren",
        "latin": "Fructus Alpiniae Oxyphyllae"
      },
      "何首乌": {
        "pinyin": "He Shou Wu",
        "latin": "Radix Polygoni Multiflori"
      },
      "艾叶": {
        "pinyin": "Ai Ye",
        "latin": "Folium Artemisiae Argyi"
      },
      "胡椒": {
        "pinyin": "Hu Jiao",
        "latin": "Fructus Piperis"
      }
    },
    "formulas": {
      "桂枝汤": {
        "pinyin": "Gui Zhi Tang",
        "en": "Cinnamon Twig Decoction"
      },
      "麻黄汤": {
        "pinyin": "Ma Huang Tang",
        "en": "Ephedra Decoction"
      },
      "白虎汤": {
        "pinyin": "Bai Hu Tang",
        "en": "White Tiger Decoction"
      },
      "小柴胡汤": {
        "pinyin": "Xiao Chai Hu Tang",
        "en": "Minor Bupleurum Decoction"
      },
      "四君子汤": {
        "pinyin": "Si Jun Zi Tang",
        "en": "Four Gentlemen Decoction"
      },
      "四物汤": {
        "pinyin": "Si Wu Tang",
        "en": "Four-Substance Decoction"
      },
      "六味地黄丸": {
        "pinyin": "Liu Wei Di Huang Wan",
        "en": "Six-Ingredient Pill with Rehmannia"
      },
      "补中益气汤": {
        "pinyin": "Bu Zhong Yi Qi Tang",
        "en": "Middle-Tonifying Qi-Boosting Decoction"
      },
      "逍遥散": {
        "pinyin": "Xiao Yao San",
        "en": "Free and Easy Wanderer Powder"
      },
      "归脾汤": {
        "pinyin": "Gui Pi Tang",
        "en": "Spleen-Restoring Decoction"
      },
      "血府逐瘀汤": {
        "pinyin": "Xue Fu Zhu Yu Tang",
        "en": "Blood Mansion Stasis-Expelling Decoction"
      },
      "炙甘草汤": {
        "pinyin": "Zhi Gan Cao Tang",
        "en": "Honey-fried Licorice Decoction"
      },
      "真武汤": {
        "pinyin": "Zhen Wu Tang",
        "en": "True Warrior Decoction"
      },
      "理中丸": {
        "pinyin": "Li Zhong Wan",
        "en": "Center-Regulating Pill"
      },
      "小青龙汤": {
        "pinyin": "Xiao Qing Long Tang",
        "en": "Minor Green-Blue Dragon Decoction"
      },
      "大承气汤": {
        "pinyin": "Da Cheng Qi Tang",
        "en": "Major Qi-Coordinating Decoction"
      },
      "半夏泻心汤": {
        "pinyin": "Ban Xia Xie Xin Tang",
        "en": "Pinellia Heart-Draining Decoction"
      },
      "二陈汤": {
        "pinyin": "Er Chen Tang",
        "en": "Two-Cured Decoction"
      },
      "温胆汤": {
        "pinyin": "Wen Dan Tang",
        "en": "Gallbladder-Warming Decoction"
      },
      "桑菊饮": {
        "pinyin": "Sang Ju Yin",
        "en": "Mulberry Leaf and Chrysanthemum Drink"
      },
      "银翘散": {
        "pinyin": "Yin Qiao San",
        "en": "Honeysuckle and Forsythia Powder"
      },
      "安宫牛黄丸": {
        "pinyin": "An Gong Niu Huang Wan",
        "en": "Peaceful Palace Bovine Bezoar Pill"
      },
      "天王补心丹": {
        "pinyin": "Tian Wang Bu Xin Dan",
        "en": "Emperor of Heaven's Special Pill to Tonify the Heart"
      },
      "生脉散": {
        "pinyin": "Sheng Mai San",
        "en": "Pulse-Engendering Powder"
      },
      "玉屏风散": {
        "pinyin": "Yu Ping Feng San",
        "en": "Jade Windscreen Powder"
      },
      "独活寄生汤": {
        "pinyin": "Du Huo Ji Sheng Tang",
        "en": "Pubescent Angelica and Taxillus Decoction"
      },
      "龙胆泻肝汤": {
        "pinyin": "Long Dan Xie Gan Tang",
        "en": "Gentiana Liver-Draining Decoction"
      },
      "藿香正气散": {
        "pinyin": "Huo Xiang Zheng Qi San",
        "en": "Agastache Qi-Rectifying Powder"
      },
      "参附汤": {
        "pinyin": "Shen Fu Tang",
        "en": "Ginseng and Aconite Decoction"
      },
      "黄连解毒汤": {
        "pinyin": "Huang Lian Jie Du Tang",
        "en": "Coptis Toxin-Resolving Decoction"
      }
    },
    "acupoints": {
      "足三里": {
        "pinyin": "Zusanli",
        "code": "ST36"
      },
      "合谷": {
        "pinyin": "Hegu",
        "code": "LI4"
      },
      "内关": {
        "pinyin": "Neiguan",
        "code": "PC6"
      },
      "三阴交": {
        "pinyin": "Sanyinjiao",
        "code": "SP6"
      },
      "百会": {
        "pinyin": "Baihui",
        "code": "GV20"
      },
      "神门": {
        "pinyin": "Shenmen",
        "code": "HT7"
      },
      "肾俞": {
        "pinyin": "Shenshu",
        "code": "BL23"
      },
      "太冲": {
        "pinyin": "Taichong",
        "code": "LR3"
      },
      "气海": {
        "pinyin": "Qihai",
        "code": "CV6"
      },
      "关元": {
        "pinyin": "Guanyuan",
        "code": "CV4"
      },
      "中脘": {
        "pinyin": "Zhongwan",
        "code": "CV12"
      },
      "风池": {
        "pinyin": "Fengchi",
        "code": "GB20"
      },
      "阳溪": {
        "pinyin": "Yangxi",
        "code": "LI5"
      },
      "膏肓": {
        "pinyin": "Gaohuang",
        "code": "BL43"
      },
      "肺俞": {
        "pinyin": "Feishu",
        "code": "BL13"
      },
      "心俞": {
        "pinyin": "Xinshu",
        "code": "BL15"
      },
      "胃俞": {
        "pinyin": "Weishu",
        "code": "BL21"
      },
      "脾俞": {
        "pinyin": "Pishu",
        "code": "BL20"
      },
      "肝俞": {
        "pinyin": "Ganshu",
        "code": "BL18"
      },
      "大椎": {
        "pinyin": "Dazhui",
        "code": "GV14"
      },
      "命门": {
        "pinyin": "Mingmen",
        "code": "GV4"
      },
      "涌泉": {
        "pinyin": "Yongquan",
        "code": "KI1"
      },
      "太溪": {
        "pinyin": "Taixi",
        "code": "KI3"
      },
      "列缺": {
        "pinyin": "Lieque",
        "code": "LU7"
      },
      "尺泽": {
        "pinyin": "Chize",
        "code": "LU5"
      },
      "曲池": {
        "pinyin": "Quchi",
        "code": "LI11"
      },
      "外关": {
        "pinyin": "Waiguan",
        "code": "TE5"
      },
      "阳陵泉": {
        "pinyin": "Yanglingquan",
        "code": "GB34"
      },
      "太阳": {
        "pinyin": "Taiyang",
        "code": "EX-HN5"
      },
      "印堂": {
        "pinyin": "Yintang",
        "code": "EX-HN3"
      }
    }
  };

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

  // 已出版样刊 PDF 终稿版式参数（实测自 2026 中文 21(6) 与英文 9(4) PDF；唯一内置预设）
  const SPECS = {
    zh: {
      name: "《中医药文化》（中文版 · 已出版样刊 PDF）",
      asciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 10.5,        // 五号（PDF 实测 10.5 pt）
      bodyLineSpacing: 310,    // PDF 实测行距 16.3 pt / 10.5 pt ≈ 1.55x -> 310 twips auto
      zhTitleEastAsia: "黑体",
      zhTitleSizePt: 28,       // PDF 实测 FZSHK 28.46 pt
      zhAuthorEastAsia: "黑体",
      zhAuthorSizePt: 12,
      zhAffilSizePt: 11,
      zhAbstractEastAsia: "楷体",
      zhAbstractSizePt: 9,
      zhMetaSizePt: 9,
      enTitleSizePt: 18,       // PDF 实测 18 pt
      enAuthorSizePt: 11,
      enAffilSizePt: 9,
      enAbstractSizePt: 9,
      h1EastAsia: "黑体",
      h1SizePt: 12,            // PDF 实测 FZHTK 12 pt
      h2EastAsia: "楷体",
      h2SizePt: 10.5,          // PDF 实测 FZKTK 10.5 pt
      h3EastAsia: "宋体",
      h3SizePt: 10.5,
      captionSizePt: 9.5,
      backHeadingEastAsia: "黑体",
      backHeadingSizePt: 10.5, // PDF 实测 p9: FZHTK 10.5 pt
      backBodyEastAsia: "楷体",
      backBodySizePt: 10.5,    // PDF 实测 p9: FZKTK 10.5 pt
      refHeadingSizePt: 11,
      refSizePt: 9.5,
      footnoteSizePt: 9,
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      cols: 1,
      pgSz: { w: 12246, h: 16498 }, // 21.60 x 29.10 cm
      pgMar: { top: 1417, bottom: 1304, left: 1304, right: 1304, header: 851, footer: 992, gutter: 0 }
    },
    en: {
      name: "Chinese Medicine and Culture (英文版 · 终稿单栏版式)",
      asciiFont: "Times New Roman",
      headingAsciiFont: "Arial",
      bodyEastAsia: "宋体",
      bodySizePt: 10,          // PDF 实测 SabonLTStd-Roman 10 pt
      bodyLineSpacing: 240,    // PDF 实测 12 pt 行距（单倍行距）
      bodyIndentTwips: 200,    // PDF 实测后续正文段首行缩进 10 pt
      titleSizePt: 20,         // PDF 实测 20 pt
      titleJc: "left",
      zhSubtitleSizePt: 20,
      authorSizePt: 10.5,
      affilSizePt: 8,
      abstractSizePt: 9,
      abstractShading: "E6E7E8", // PDF 实测 #e6e7e8
      h1SizePt: 12,            // PDF 实测 12 pt 暗红
      h1Color: "952B2C",
      h2SizePt: 10,            // PDF 实测 10 pt 暗红
      h2Color: "952B2C",
      h3SizePt: 10,
      notesHeadingSizePt: 12,  // PDF 实测 Notes 12 pt 暗红
      notesHeadingColor: "952B2C",
      noteSizePt: 10,
      backHeadingSizePt: 9.5,  // PDF 实测 p11: HelveticaNeueLTStd-Hv 9.5 pt #952b2c
      backHeadingColor: "952B2C",
      backBodySizePt: 10,      // PDF 实测 p11: SabonLTStd-Roman 10 pt
      captionSizePt: 8,        // PDF 实测 Figure/Table 8 pt
      tableCellSizePt: 9,      // PDF 实测 Table cell 9 pt
      refSizePt: 8,            // PDF 实测 References 8 pt
      refHangingTwips: 360,    // PDF 实测悬挂缩进 18 pt
      footnoteSizePt: 8,       // PDF 实测首页左下角脚注 8 pt
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      cols: 1,                 // 终稿单栏版式（不做双栏，彻底杜绝分节断页）
      pgSz: { w: 12240, h: 16200 }, // 21.59 x 28.57 cm
      pgMar: { top: 1200, bottom: 1300, left: 1134, right: 1134, header: 680, footer: 720, gutter: 0 }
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
    SPECS,
    getSpec,
    buildProtectedMask,
    neighborHasCJK,
    shouldSkipPunctPara,
    countChineseWords,
    detectHeadingLevel
  };
})(typeof window !== "undefined" ? window : globalThis);
