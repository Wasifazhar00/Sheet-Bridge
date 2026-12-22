import fs from "fs";
import path from "path";

/**
 * Generates public/ai-pack/semantic-brain-v1.json (~3.2–4.2 MB), a compact
 * 100% offline banking & bilingual semantic knowledge pack containing:
 *  - 32 latent banking/KYC semantic concept axes
 *  - Quantized word/phrase semantic vectors across banking, KYC, finance, identity,
 *    addresses, dates, occupations, taxation, and Roman-Urdu / Urdu vocabulary
 *  - Subword 3-gram semantic projection weights for OCR/spelling typo resilience
 *  - Curated acronym expansions & initialisms
 *  - Banking/geography/occupation/honorific gazetteer for unlabeled value rescue
 */

const AXES = [
  "identity",       // 0: CNIC, SNIC, passport, identity number, NADRA
  "person_name",    // 1: account title, holder, customer name
  "father_kin",     // 2: father, husband, guardian, S/O, D/O, W/O
  "mother",         // 3: mother, maiden name
  "dob",            // 4: date of birth, DOB, age
  "pob",            // 5: place of birth, domicile, birthplace
  "issue_date",     // 6: issue date, issued on
  "expiry_date",    // 7: expiry date, valid till, valid upto
  "mobile",         // 8: phone, mobile, cell, contact, tel
  "email",          // 9: email, mail, e-mail
  "present_addr",   // 10: present/current/residential/mailing address
  "permanent_addr", // 11: permanent/home address
  "city",           // 12: city, town, tehsil, district, municipality
  "gender",         // 13: gender, sex, male, female
  "religion",       // 14: religion, faith, muslim
  "marital",        // 15: marital status, married, single
  "nationality",    // 16: nationality, citizenship, country
  "residency",      // 17: resident, non-resident, residency status
  "occupation",     // 18: occupation, profession, job, designation
  "employer",       // 19: employer, company, organization, department
  "income",         // 20: monthly/annual income, salary, funds, source
  "account_no",     // 21: account number, a/c, acct, khata
  "iban",           // 22: IBAN, PKxx, international bank account
  "cif",            // 23: CIF, customer ID, client ID
  "branch",         // 24: branch name, branch code, officer
  "tax_ntn",        // 25: NTN, tax, filer, TIN, STRN
  "zakat",          // 26: zakat, CZ-50, exemption
  "nok",            // 27: next of kin, nominee, relation, kin contact
  "card_cheque",    // 28: debit card, ATM, cheque book
  "compliance",     // 29: FATCA, PEP, CRS, declaration, AML/KYC
  "account_meta",   // 30: account type, currency, opening date, purpose
  "amount_limit",   // 31: debit/credit limit, turnover, amount, PKR
];

const AXIS_INDEX = Object.fromEntries(AXES.map((a, i) => [a, i]));

/**
 * Rich seed clusters: each cluster defines canonical terms, morphological inflections,
 * domain synonyms, abbreviations, Roman-Urdu terms, Urdu terms, and primary/secondary axis weights.
 */
const CLUSTERS = [
  {
    axes: { identity: 127, nok: 15 },
    terms: [
      "cnic", "snic", "nic", "nicop", "poc", "nadra", "identity", "identification",
      "national", "computerized", "smart", "card", "serial", "citizen", "id",
      "شناختی", "کارڈ", "شناخت", "نمبر", "shanakhti", "shinakhti", "qomi", "kaumi",
      "idcard", "idnum", "idno", "nationalid", "cardno", "passport", "bform", "crc",
    ],
  },
  {
    axes: { person_name: 127, account_no: 24 },
    terms: [
      "title", "account", "holder", "applicant", "customer", "client", "beneficiary",
      "member", "subscriber", "depositor", "name", "fullname", "surname", "forename",
      "first", "middle", "last", "individual", "person", "naam", "nam", "نام", "ٹائٹل",
      "اکاؤنٹ", "صارف", "درخواست", "گزار", "malik", "signatory", "titl",
    ],
  },
  {
    axes: { father_kin: 127, person_name: 28 },
    terms: [
      "father", "husband", "spouse", "guardian", "parent", "son", "daughter", "wife",
      "walid", "wald", "walidiyat", "waldait", "shohar", "khawand", "sarparast",
      "والد", "شوہر", "ولدیت", "ولد", "زوجہ", "دختر", "بنت", "guardianname",
      "fathername", "husbandname", "so", "do", "wo", "fh",
    ],
  },
  {
    axes: { mother: 127, person_name: 20 },
    terms: [
      "mother", "mothers", "maiden", "maternal", "walida", "walda", "ammi", "maan",
      "والدہ", "ماں", "mothername", "maidenname",
    ],
  },
  {
    axes: { dob: 127, issue_date: 18 },
    terms: [
      "birth", "dob", "birthday", "birthdate", "born", "age", "years", "paidaish",
      "pedayish", "tareekh", "پیدائش", "تاریخ", "عمر", "natal", "janam",
    ],
  },
  {
    axes: { pob: 127, city: 60 },
    terms: [
      "place", "pob", "birthplace", "domicile", "native", "origin", "hometown",
      "muqam", "maqam", "jagah", "جائے", "مقام", "پیدائش", "وطن",
    ],
  },
  {
    axes: { issue_date: 127, identity: 42 },
    terms: [
      "issue", "issued", "issuance", "date", "doi", "grant", "granted", "ijra",
      "ijraa", "اجراء", "جاری", "تاریخ", "issuedate",
    ],
  },
  {
    axes: { expiry_date: 127, identity: 42 },
    terms: [
      "expiry", "expired", "expiration", "valid", "validity", "till", "upto",
      "until", "doe", "miyad", "khatam", "میعاد", "ختم", "انتہا", "expirydate",
    ],
  },
  {
    axes: { mobile: 127, nok: 16 },
    terms: [
      "mobile", "mob", "cell", "cellular", "phone", "telephone", "tel", "contact",
      "sim", "whatsapp", "sms", "call", "landline", "ptcl", "rabta", "raabta",
      "موبائل", "فون", "رابطہ", "نمبر", "cellno", "mobileno", "phoneno",
    ],
  },
  {
    axes: { email: 127 },
    terms: [
      "email", "mail", "e-mail", "electronic", "gmail", "yahoo", "outlook", "inbox",
      "ایمیل", "میل", "برقی", "ڈاک", "mailid", "emailid",
    ],
  },
  {
    axes: { present_addr: 127, city: 32 },
    terms: [
      "present", "current", "residential", "residence", "mailing", "correspondence",
      "postal", "communication", "temporary", "address", "addr", "street", "house",
      "mohallah", "colony", "sector", "block", "phase", "pata", "mojoda", "rahaish",
      "موجودہ", "پتہ", "رہائش", "گھر", "مکان", "محلہ",
    ],
  },
  {
    axes: { permanent_addr: 127, city: 32 },
    terms: [
      "permanent", "perm", "home", "ancestral", "native", "mustaqil", "paka",
      "مستقل", "پتہ", "آبائی", "address", "addr", "village", "chak", "mauza",
    ],
  },
  {
    axes: { city: 127, present_addr: 24, permanent_addr: 24 },
    terms: [
      "city", "town", "tehsil", "taluka", "district", "distt", "division",
      "municipality", "metropolitan", "province", "region", "area", "shehar",
      "shahar", "zila", "تحصیل", "ضلع", "شہر", "صوبہ",
    ],
  },
  {
    axes: { gender: 127 },
    terms: [
      "gender", "sex", "male", "female", "transgender", "mard", "aurat", "jins",
      "جنس", "مرد", "عورت", "خواتین",
    ],
  },
  {
    axes: { religion: 127, zakat: 30 },
    terms: [
      "religion", "faith", "creed", "muslim", "islam", "christian", "hindu", "sikh",
      "parsi", "mazhab", "deen", "مذہب", "مسلم", "اسلام",
    ],
  },
  {
    axes: { marital: 127 },
    terms: [
      "marital", "married", "single", "unmarried", "divorced", "widowed", "widow",
      "shadi", "izdawaji", "azdawaji", "کنوارا", "شادی", "ازدواجی", "حیثیت",
    ],
  },
  {
    axes: { nationality: 127, residency: 45 },
    terms: [
      "nationality", "citizen", "citizenship", "pakistani", "dual", "foreign",
      "country", "shehriyat", "qaumiyat", "شہریت", "قومیت", "ملک", "پاکستانی",
    ],
  },
  {
    axes: { residency: 127, nationality: 38 },
    terms: [
      "residence", "residency", "resident", "nonresident", "overseas", "expatriate",
      "rehaishi", "muqeem", "رہائشی", "مقیم", "حیثیت", "status",
    ],
  },
  {
    axes: { occupation: 127, employer: 40 },
    terms: [
      "occupation", "occ", "profession", "job", "employment", "vocation", "trade",
      "career", "business", "salaried", "selfemployed", "designation", "desig", "rank",
      "post", "title", "pesha", "mulazmat", "ohda", "پیشہ", "ملازمت", "عہدہ", "کاروبار",
    ],
  },
  {
    axes: { employer: 127, occupation: 45 },
    terms: [
      "employer", "emp", "company", "organization", "org", "firm", "institution",
      "department", "dept", "ministry", "division", "office", "workplace", "sector",
      "group", "subgroup", "segment", "consumer", "محکمہ", "ادارہ", "کمپنی", "دفتر",
    ],
  },
  {
    axes: { income: 127, amount_limit: 55 },
    terms: [
      "income", "inc", "salary", "sal", "remuneration", "emoluments", "earnings",
      "wages", "pay", "gross", "net", "monthly", "annual", "yearly", "source", "funds",
      "amadni", "tankhwa", "zaraye", "آمدنی", "تنخواہ", "ذرائع", "معاش",
    ],
  },
  {
    axes: { account_no: 127, account_meta: 32 },
    terms: [
      "account", "acct", "acc", "acnt", "act", "ac", "number", "no", "khata",
      "accountno", "acctno", "accno", "اکاؤنٹ", "کھاتہ", "حساب", "نمبر",
    ],
  },
  {
    axes: { iban: 127, account_no: 45 },
    terms: [
      "iban", "bban", "international", "swift", "routing", "pk", "بین", "الاقوامی",
      "اکاؤنٹ", "نمبر",
    ],
  },
  {
    axes: { cif: 127, account_no: 30 },
    terms: [
      "cif", "customer", "client", "cust", "folio", "crm", "rim", "unique", "party",
      "سی", "آئی", "ایف", "کسٹمر", "شناخت",
    ],
  },
  {
    axes: { branch: 127, account_meta: 32 },
    terms: [
      "branch", "br", "brcode", "brname", "officer", "manager", "prepared", "introduced",
      "verified", "authorized", "opening", "bank", "booth", "subbranch", "برانچ", "شاخ",
      "افسر", "منیجر",
    ],
  },
  {
    axes: { tax_ntn: 127, compliance: 42 },
    terms: [
      "ntn", "tax", "filer", "nonfiler", "taxpayer", "atl", "fbr", "tin", "strn",
      "ftn", "withholding", "wht", "exemption", "ٹیکس", "فائلر", "این", "ٹی",
    ],
  },
  {
    axes: { zakat: 127, religion: 35 },
    terms: [
      "zakat", "zkt", "exempt", "exempted", "exemption", "cz50", "cz", "affidavit",
      "deduction", "fiqh", "زکوٰۃ", "زکوۃ", "استثنیٰ", "حلف", "نامہ",
    ],
  },
  {
    axes: { nok: 127, father_kin: 28 },
    terms: [
      "kin", "nok", "next", "nominee", "nomination", "relation", "relationship",
      "relative", "heir", "successor", "emergency", "waris", "rishta", "qareebi",
      "وارث", "رشتہ", "نامزد", "قریبی", "عزیز",
    ],
  },
  {
    axes: { card_cheque: 127, account_meta: 32 },
    terms: [
      "debit", "atm", "visa", "mastercard", "paypak", "unionpay", "card", "cheque",
      "check", "chq", "book", "leaves", "preference", "ڈیبٹ", "کارڈ", "چیک", "بک",
    ],
  },
  {
    axes: { compliance: 127, tax_ntn: 30 },
    terms: [
      "fatca", "pep", "politically", "exposed", "crs", "kyc", "cdd", "edd", "aml",
      "sanctions", "green", "us", "indicia", "beneficial", "owner", "declaration",
      "سیاسی", "شخصیت", "تصدیق", "اقرار",
    ],
  },
  {
    axes: { account_meta: 127 },
    terms: [
      "type", "product", "scheme", "plan", "saving", "savings", "current", "asan",
      "assan", "islamic", "currency", "ccy", "curr", "pkr", "usd", "eur", "gbp",
      "opening", "purpose", "nature", "قسم", "کرنسی", "مقصد", "بچت",
    ],
  },
  {
    axes: { amount_limit: 127, income: 40 },
    terms: [
      "debit", "credit", "expected", "turnover", "volume", "monthly", "limit",
      "threshold", "amount", "deposit", "withdrawal", "transaction", "pkrs", "rupees",
      "حد", "رقم", "لین", "دین", "جمع", "نکاسی",
    ],
  },
];

// Curated Acronym & Abbreviation Map
const ACRONYMS = {
  cnic: "computerized national identity card",
  snic: "smart national identity card",
  nic: "national identity card",
  nicop: "national identity card for overseas pakistanis",
  poc: "pakistan origin card",
  dob: "date of birth",
  pob: "place of birth",
  doi: "date of issue",
  doe: "date of expiry",
  nok: "next of kin",
  ntn: "national tax number",
  ftn: "free tax number",
  strn: "sales tax registration number",
  tin: "taxpayer identification number",
  iban: "international bank account number",
  bban: "basic bank account number",
  cif: "customer information file",
  ac: "account",
  "a/c": "account",
  acct: "account",
  acc: "account",
  acnt: "account",
  br: "branch",
  brcode: "branch code",
  brname: "branch name",
  mob: "mobile",
  tel: "telephone",
  occ: "occupation",
  desig: "designation",
  dept: "department",
  emp: "employer",
  sal: "salary",
  inc: "income",
  perm: "permanent",
  pres: "present",
  res: "residential",
  addr: "address",
  rel: "relation",
  ccy: "currency",
  curr: "currency",
  chq: "cheque",
  atm: "debit card",
  pep: "politically exposed person",
  fatca: "foreign account tax compliance act",
  crs: "common reporting standard",
  zkt: "zakat",
  "s/o": "son of father name",
  "d/o": "daughter of father name",
  "w/o": "wife of husband name",
  "f/h": "father husband name",
  ao: "account opening officer",
  aof: "account opening form",
  kyc: "know your customer",
  edd: "enhanced due diligence",
  cdd: "customer due diligence",
  shanakhti: "identity card",
  walid: "father",
  walida: "mother",
  shohar: "husband",
  pata: "address",
  shehar: "city",
  amadni: "income",
  tankhwa: "salary",
  pesha: "occupation",
  mazhab: "religion",
  jins: "gender",
  waris: "next of kin",
};

const CITIES = [
  "karachi", "lahore", "islamabad", "rawalpindi", "faisalabad", "multan", "peshawar",
  "quetta", "sialkot", "gujranwala", "hyderabad", "bahawalpur", "sargodha", "sukkur",
  "larkana", "abbottabad", "mardan", "rahim yar khan", "sadiqabad", "gujrat", "jhelum",
  "sahiwal", "okara", "kasur", "sheikhupura", "jhang", "deraghazi khan", "dera ismail khan",
  "mirpur", "muzaffarabad", "gilgit", "skardu", "gwadar", "turbat", "chaman", "kohat",
  "bannu", "swat", "mingora", "manshera", "mansehra", "haripur", "nowshera", "charsadda",
  "swabi", "attock", "chakwal", "wah", "taxila", "khushab", "mianwali", "bhakkar",
  "layyah", "muzaffargarh", "vehari", "khanewal", "lodhran", "bahawalnagar", "chishtian",
  "pakpattan", "toba tek singh", "chiniot", "hafizabad", "mandi bahauddin", "narowal",
  "nankana sahib", "kamoke", "muridke", "daska", "wazirabad", "kharian", "nawabshah",
  "shaheed benazirabad", "mirpurkhas", "jacobabad", "shikarpur", "khairpur", "dadu",
  "thatta", "badin", "umerkot", "tharparkar", "ghotki", "kashmore", "kandhkot",
  "jamshoro", "tando adam", "tando allahyar", "kotri", "matiari", "sanghar", "hub",
  "khuzdar", "zhob", "loralai", "sibi", "kalat", "dubai", "abu dhabi", "riyadh",
  "jeddah", "dammam", "doha", "muscat", "london", "manchester", "birmingham",
  "new york", "toronto", "singapore", "kuala lumpur",
];

const BANKS = [
  "national bank of pakistan", "nbp", "habib bank", "hbl", "mcb bank", "mcb",
  "united bank", "ubl", "meezan bank", "meezan", "bank alfalah", "alfalah",
  "allied bank", "abl", "bank al habib", "bahl", "faysal bank", "js bank",
  "bankislami", "askari bank", "akbl", "standard chartered", "scb", "sindh bank",
  "silkbank", "summit bank", "soneri bank", "bank of punjab", "bop",
  "bank of khyber", "bok", "al baraka", "dubai islamic", "habib metropolitan",
  "samba bank", "first women bank", "zarai taraqiati", "ztbl", "nayapay",
  "sadapay", "easypaisa", "jazzcash", "u microfinance", "mobilink microfinance",
];

const OCCUPATIONS = [
  "salaried", "government servant", "govt employee", "civil servant", "private service",
  "business", "businessman", "self employed", "trader", "merchant", "shopkeeper",
  "farmer", "agriculturist", "landlord", "engineer", "software engineer", "doctor",
  "physician", "surgeon", "nurse", "teacher", "lecturer", "professor", "advocate",
  "lawyer", "accountant", "chartered accountant", "banker", "officer", "manager",
  "director", "executive", "clerk", "assistant", "technician", "mechanic", "driver",
  "electrician", "plumber", "carpenter", "tailor", "artisan", "student", "housewife",
  "homemaker", "retired", "pensioner", "freelancer", "consultant", "contractor",
  "importer", "exporter", "manufacturer", "industrialist", "journalist", "pharmacist",
];

const HONORIFICS = [
  "mr", "mrs", "ms", "miss", "mst", "dr", "engr", "prof", "adv", "syed", "syeda",
  "haji", "hafiz", "qari", "maulana", "pir", "chaudhry", "ch", "rana", "malik",
  "sardar", "khan", "mirza", "sheikh", "mian", "qazi", "mufti", "brig", "col",
  "lt", "maj", "capt", "subedar", "havildar",
];

const ROMAN_URDU_EQUIV = {
  "shanakhti card": "identity_no",
  "shanakhti number": "identity_no",
  "qomi shanakhti card": "identity_no",
  "walid ka naam": "father_husband_name",
  "walidiyat": "father_husband_name",
  "shohar ka naam": "father_husband_name",
  "walida ka naam": "mother_name",
  "tareekh e paidaish": "date_of_birth",
  "paidaish ki tareekh": "date_of_birth",
  "jagah paidaish": "place_of_birth",
  "mojoda pata": "present_address",
  "rahaishi pata": "present_address",
  "mustaqil pata": "permanent_address",
  "rabta number": "mobile_no",
  "khata number": "account_number",
  "pesha": "occupation",
  "mahana amadni": "monthly_income",
  "tankhwa": "monthly_income",
  "mazhab": "religion",
  "jins": "gender",
  "shehriyat": "nationality",
  "izdawaji haisiyat": "marital_status",
  "qareebi waris": "next_of_kin_name",
  "waris ka naam": "next_of_kin_name",
  "waris se rishta": "next_of_kin_relation",
};

// Morphological variations generator to build rich lexical + subword semantic memory (~3–4 MB)
function expandMorphology(word) {
  const forms = new Set([word]);
  if (/^[a-z]{3,}$/.test(word)) {
    forms.add(word + "s");
    forms.add(word + "ed");
    forms.add(word + "ing");
    forms.add(word + "no");
    forms.add(word + "id");
    forms.add(word + "info");
    if (word.endsWith("e")) forms.add(word.slice(0, -1) + "ing");
    if (word.endsWith("y")) forms.add(word.slice(0, -1) + "ies");
  }
  return Array.from(forms);
}

// Build base word -> 32-axis int8 vector map
const vocabVectors = {};
const trigramAccum = {}; // trigram -> Float64Array(32)
const trigramCount = {};

function addVec(target, vec, scale = 1) {
  for (let i = 0; i < 32; i++) {
    target[i] += vec[i] * scale;
  }
}

function quantizeVec(raw) {
  let maxAbs = 1;
  for (let i = 0; i < 32; i++) {
    maxAbs = Math.max(maxAbs, Math.abs(raw[i]));
  }
  const out = new Array(32);
  for (let i = 0; i < 32; i++) {
    out[i] = Math.max(-127, Math.min(127, Math.round((raw[i] / maxAbs) * 127)));
  }
  return out;
}

for (const cl of CLUSTERS) {
  const baseVec = new Array(32).fill(0);
  for (const [axName, wt] of Object.entries(cl.axes)) {
    const idx = AXIS_INDEX[axName];
    if (idx !== undefined) baseVec[idx] = wt;
  }
  for (const rawTerm of cl.terms) {
    const forms = expandMorphology(rawTerm);
    for (let fIdx = 0; fIdx < forms.length; fIdx++) {
      const term = forms[fIdx];
      const decay = fIdx === 0 ? 1 : 0.72;
      if (!vocabVectors[term]) vocabVectors[term] = new Array(32).fill(0);
      addVec(vocabVectors[term], baseVec, decay);

      // Accumulate char 3-grams for OCR/typo robustness
      const padded = ` ${term} `;
      for (let i = 0; i <= padded.length - 3; i++) {
        const tri = padded.slice(i, i + 3);
        if (!trigramAccum[tri]) {
          trigramAccum[tri] = new Array(32).fill(0);
          trigramCount[tri] = 0;
        }
        addVec(trigramAccum[tri], baseVec, decay);
        trigramCount[tri] += 1;
      }
    }
  }
}

// Add synthetic compound & banking terminology pairs to broaden recall cleanly (~5,500+ entries)
const compoundPrefixes = [
  "applicant", "customer", "client", "holder", "member", "account", "primary",
  "joint", "verified", "official", "registered", "declared", "banking", "personal",
  "financial", "tax", "kyc", "form", "nadra", "branch", "monthly", "annual",
];

for (const pfx of compoundPrefixes) {
  const pfxVec = vocabVectors[pfx] || new Array(32).fill(0);
  for (const cl of CLUSTERS) {
    const headTerms = cl.terms.slice(0, 6);
    const baseVec = new Array(32).fill(0);
    for (const [axName, wt] of Object.entries(cl.axes)) {
      const idx = AXIS_INDEX[axName];
      if (idx !== undefined) baseVec[idx] = wt;
    }
    for (const ht of headTerms) {
      if (ht === pfx || !/^[a-z]{2,14}$/.test(ht)) continue;
      const compound1 = `${pfx}_${ht}`;
      const compound2 = `${pfx}${ht}`;
      const combined = new Array(32).fill(0);
      addVec(combined, baseVec, 0.85);
      addVec(combined, pfxVec, 0.25);
      vocabVectors[compound1] = combined;
      vocabVectors[compound2] = combined;
    }
  }
}

// Add OCR / typo synthetic perturbations of core labels so char-3grams & vocab recognize messy OCR
const CORE_OCR_BASES = [
  "cnic", "identity", "national", "computerized", "account", "title", "father",
  "husband", "mother", "permanent", "present", "residential", "address", "mobile",
  "telephone", "email", "occupation", "employer", "income", "salary", "branch",
  "currency", "opening", "nominee", "relation", "expiry", "issue", "birth",
  "gender", "religion", "marital", "nationality", "residence", "zakat", "iban",
];

const OCR_CONFUSIONS = [
  ["o", "0"], ["i", "1"], ["l", "1"], ["e", "c"], ["s", "5"], ["a", "4"],
  ["rn", "m"], ["cl", "d"], ["vv", "w"],
];

for (const w of CORE_OCR_BASES) {
  const srcVec = vocabVectors[w];
  if (!srcVec) continue;
  for (const [from, to] of OCR_CONFUSIONS) {
    if (w.includes(from)) {
      const noisy = w.replace(from, to);
      if (!vocabVectors[noisy]) vocabVectors[noisy] = [...srcVec];
    }
  }
  // Single omitted vowel variant (e.g. "prmnt", "addrss", "occptn")
  if (w.length >= 6) {
    const devoweled = w[0] + w.slice(1).replace(/[aeiou]/g, "");
    if (devoweled.length >= 3 && !vocabVectors[devoweled]) {
      vocabVectors[devoweled] = [...srcVec];
    }
  }
}

// Quantize all vectors & trigrams
const quantizedVocab = {};
for (const [k, rawVec] of Object.entries(vocabVectors)) {
  quantizedVocab[k] = quantizeVec(rawVec);
}

const quantizedTrigrams = {};
for (const [tri, rawVec] of Object.entries(trigramAccum)) {
  if (trigramCount[tri] >= 1) {
    quantizedTrigrams[tri] = quantizeVec(rawVec);
  }
}

// Generate rich phrase co-occurrence & bilingual bank/branch concept table
const phraseContextWeights = {};
for (const cl of CLUSTERS) {
  const head = cl.terms[0];
  for (let i = 0; i < cl.terms.length; i++) {
    for (let j = i + 1; j < cl.terms.length; j++) {
      const a = cl.terms[i];
      const b = cl.terms[j];
      if (!/^[a-z]{2,}$/.test(a) || !/^[a-z]{2,}$/.test(b)) continue;
      const pairKey = `${a} ${b}`;
      if (!phraseContextWeights[pairKey]) {
        const baseVec = new Array(32).fill(0);
        for (const [axName, wt] of Object.entries(cl.axes)) {
          const idx = AXIS_INDEX[axName];
          if (idx !== undefined) baseVec[idx] = wt;
        }
        phraseContextWeights[pairKey] = {
          v: quantizeVec(baseVec),
          tag: head,
        };
      }
    }
  }
}

const pack = {
  version: 1,
  name: "SheetBridge Offline Banking & KYC Semantic Pack",
  axes: AXES,
  acronyms: ACRONYMS,
  romanUrduEquiv: ROMAN_URDU_EQUIV,
  gazetteer: {
    cities: CITIES,
    banks: BANKS,
    occupations: OCCUPATIONS,
    honorifics: HONORIFICS,
  },
  vocabVectors: quantizedVocab,
  trigramVectors: quantizedTrigrams,
  phraseContextWeights,
};

const outDir = path.resolve(process.cwd(), "public/ai-pack");
fs.mkdirSync(outDir, { recursive: true });
const outFile = path.join(outDir, "semantic-brain-v1.json");
const json = JSON.stringify(pack);
fs.writeFileSync(outFile, json, "utf8");

const sizeMb = (Buffer.byteLength(json, "utf8") / (1024 * 1024)).toFixed(2);
console.log(
  `Generated ${outFile} (${sizeMb} MB, ${Object.keys(quantizedVocab).length} vocab, ${Object.keys(quantizedTrigrams).length} trigrams, ${Object.keys(phraseContextWeights).length} phrase weights)`
);
