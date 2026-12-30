import type {
  AiMiniToolsConfig,
  CustomSynonymEntry,
  FieldRule,
  FieldType,
} from "../types";
import { normalizeForMatching } from "./urduText";
import { parseFlexibleDate } from "./validation";

const CUSTOM_SYNONYMS_KEY = "sheetbridge_custom_synonyms_v1";
const AI_CONFIG_KEY = "sheetbridge_ai_tools_config_v1";

export const DEFAULT_AI_TOOLS_CONFIG: AiMiniToolsConfig = {
  autoMatchOnDrop: true,
  autoLearnSingleEdit: true,
  ocrDigitRepair: true,
  valueContextRescue: true,
  matchingMode: "balanced",
};

interface SemanticPackJson {
  version: number;
  name: string;
  axes: string[];
  acronyms: Record<string, string>;
  romanUrduEquiv: Record<string, string>;
  gazetteer: {
    cities: string[];
    banks: string[];
    occupations: string[];
    honorifics: string[];
  };
  vocabVectors: Record<string, number[]>;
  trigramVectors: Record<string, number[]>;
  phraseContextWeights: Record<string, { v: number[]; tag: string }>;
}

// ---------- Compact built-in fallback knowledge (available immediately from frame 0) ----------

const FALLBACK_ACRONYMS: Record<string, string> = {
  cnic: "computerized national identity card",
  snic: "smart national identity card",
  nic: "national identity card",
  nicop: "national identity card overseas pakistanis",
  dob: "date of birth",
  pob: "place of birth",
  doi: "date of issue",
  doe: "date of expiry",
  nok: "next of kin",
  ntn: "national tax number",
  tin: "taxpayer identification number",
  iban: "international bank account number",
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
  bus: "business",
  off: "office",
  rel: "relation",
  ccy: "currency",
  curr: "currency",
  chq: "cheque",
  atm: "debit card",
  pep: "politically exposed person",
  zkt: "zakat",
  "s/o": "son of father name",
  "d/o": "daughter of father name",
  "w/o": "wife of husband name",
  "f/h": "father husband name",
  ao: "account opening officer",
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

const STOPWORDS = new Set([
  "of", "the", "and", "or", "for", "to", "in", "on", "by", "as", "per", "with",
  "no", "num", "number", "no.", "#", "details", "detail", "info", "information",
  "please", "enter", "if", "any", "applicable",
]);

const CORE_CONCEPT_CLUSTERS: Record<string, string[]> = {
  identity_no: [
    "cnic", "snic", "nic", "nicop", "poc", "computerized national identity card",
    "national identity card", "national id", "national id card", "identity card",
    "identity number", "identity no", "id card", "id card no", "id no", "id number",
    "nadra id", "citizen id", "shanakhti card", "shanakhti number", "شناختی کارڈ", "شناختی نمبر",
  ],
  title_of_account: [
    "title of account", "account title", "a/c title", "act title", "اکاؤنٹ ٹائٹل",
  ],
  name_as_per_cnic: [
    "name as per cnic", "customer name", "applicant name", "holder name", "account holder name",
    "full name", "client name", "name of applicant", "name of customer", "account holder",
    "signatory name", "name", "نام",
  ],
  father_husband_name: [
    "father husband name", "father name", "fathers name", "husband name", "guardian name",
    "parent name", "f/h name", "s/o", "d/o", "w/o", "son of", "daughter of", "wife of",
    "walid ka naam", "walidiyat", "shohar ka naam", "والد کا نام", "شوہر کا نام", "ولدیت",
  ],
  mother_name: [
    "mother name", "mothers name", "maiden name", "mother maiden name", "walida ka naam", "والدہ کا نام",
  ],
  account_number: [
    "account number", "account no", "acct no", "acc no", "a/c no", "ac no", "acnt no",
    "bank account number", "bank account no", "account id", "khata number", "اکاؤنٹ نمبر", "کھاتہ نمبر",
  ],
  iban: [
    "iban", "iban number", "iban no", "international bank account number", "بین الاقوامی اکاؤنٹ نمبر",
  ],
  cif_no: [
    "cif", "cif no", "cif number", "customer id", "cust id", "client id", "customer number", "سی آئی ایف",
  ],
  date_of_birth: [
    "date of birth", "dob", "birth date", "birthday", "birthdate", "tareekh e paidaish", "تاریخ پیدائش",
  ],
  place_of_birth: [
    "place of birth", "pob", "birth place", "birthplace", "city of birth", "jagah paidaish", "جائے پیدائش",
  ],
  country_of_birth: [
    "country of birth", "birth country", "country birth", "cob", "country (birth)", "place / country of birth", "ملک پیدائش",
  ],
  cnic_issue_date: [
    "cnic issue date", "cnic issue", "issue date", "date of issue", "issued on", "issuance date",
    "doi", "id issue date", "id issue", "اجراء کی تاریخ",
  ],
  cnic_expiry_date: [
    "cnic expiry date", "cnic expiry", "cnic exp", "cnic valid upto", "cnic valid till", "cnic valid until",
    "cnic validity", "expiry date", "date of expiry", "valid till", "valid upto", "valid until", "validity",
    "exp date", "expiration date", "doe", "id expiry date", "id exp", "میعاد ختم",
  ],
  mobile_no: [
    "mobile", "mobile no", "mobile number", "mob", "mob no", "cell", "cell no", "cell number",
    "phone", "phone no", "phone number", "contact", "contact no", "contact number",
    "contact no pakistan", "contact no (pakistan)", "contact pakistan",
    "primary phone", "primary mobile", "tel", "telephone", "whatsapp", "whatsapp no", "rabta number", "موبائل", "فون نمبر",
  ],
  alternate_mobile_no: [
    "other phone", "other phone no", "other phone number", "other mobile", "other mobile no", "other number",
    "contact no (other)", "contact no other", "other contact", "other contact no",
    "alternate phone", "alternate mobile", "alt phone", "alt mobile", "alt contact", "secondary phone",
    "secondary mobile", "additional phone", "additional mobile", "2nd phone", "2nd mobile", "phone 2", "mobile 2",
    "second phone", "second mobile", "extra phone", "دوسرا نمبر", "متبادل نمبر",
  ],
  residence_phone: [
    "residence phone", "res phone", "home phone", "landline", "landline no", "ptcl", "ptcl no",
    "tel res", "telephone residence", "residential phone", "گھر کا نمبر",
  ],
  office_phone: [
    "office phone", "off phone", "work phone", "business phone", "tel off", "telephone office",
    "company phone", "employer phone", "دفتر کا نمبر",
  ],
  email_address: [
    "email", "e-mail", "email address", "email id", "mail id", "ای میل",
  ],
  present_address: [
    "present address", "current address", "residential address", "res address", "mailing address",
    "correspondence address", "postal address", "temporary address", "address", "mojoda pata", "موجودہ پتہ", "پتہ",
  ],
  permanent_address: [
    "permanent address", "perm address", "home address", "native address", "mustaqil pata", "مستقل پتہ",
  ],
  present_city: ["present city", "current city", "city / state", "city state", "city", "town", "municipality", "district", "tehsil", "shehar", "شہر", "ضلع", "تحصیل"],
  permanent_city: ["permanent city", "perm city", "home city"],
  gender: ["gender", "sex", "jins", "جنس"],
  religion: ["religion", "faith", "mazhab", "مذہب"],
  marital_status: ["marital status", "married", "civil status", "izdawaji haisiyat", "ازدواجی حیثیت"],
  nationality: ["nationality", "citizenship", "country of citizenship", "shehriyat", "شہریت"],
  residence_status: ["residence status", "residency", "resident status", "residential status", "رہائشی حیثیت"],
  country_of_residence: [
    "country of residence", "residence country", "country of stay", "residing country",
    "country of tax residence", "country of tax residency", "tax residence country",
    "tax residency country", "jurisdiction of residence", "jurisdiction of tax residence",
    "crs country", "residential country", "رہائش کا ملک",
  ],
  occupation: [
    "occupation", "occ", "profession", "job", "employment type", "vocation",
    "nature of business", "nature of customer business", "nature of customer's business", "pesha", "پیشہ",
  ],
  employer_name: [
    "employer name", "employer", "name of customer's business", "name of customer business",
    "customer business name", "business name", "name of business", "company name", "company",
    "organization", "org name", "workplace", "office name", "آجر کا نام",
  ],
  designation: ["designation", "desig", "rank", "post", "job title", "position", "role", "عہدہ"],
  department: ["department", "parent department", "dept", "division", "section", "محکمہ"],
  present_department: ["present dept / posting", "present dept", "present department", "place of posting", "posting"],
  employee_no: ["cmc / employee no", "employee no", "employee number", "cmc no", "cmc", "service no"],
  public_servant_bs_grade: ["public servant bs grade", "bs grade", "bps grade", "bps", "pay scale"],
  monthly_income: [
    "monthly income", "income", "salary", "monthly salary", "gross income", "annual income",
    "estimated income", "expected monthly turnover", "expected monthly turnover (pkr)",
    "expected turnover", "monthly turnover", "monthly turnover amount",
    "estimated monthly turnover", "projected monthly turnover", "anticipated monthly turnover",
    "expected monthly debit amount", "expected monthly debit", "expected monthly debit turnover",
    "monthly debit amount", "monthly debit", "monthly debit turnover", "expected debit amount", "expected debit",
    "expected monthly credit amount", "expected monthly credit", "expected monthly credit turnover",
    "monthly credit amount", "monthly credit", "monthly credit turnover", "expected credit amount", "expected credit",
    "remuneration", "emoluments", "earnings", "mahana amadni", "tankhwa", "آمدنی",
  ],
  business_address: [
    "business address", "bus address", "bus. address", "office address", "employer address",
    "work address", "workplace address", "company address", "shop address", "address of business",
    "address of employer", "کاروباری پتہ", "دفتر کا پتہ",
  ],
  account_type: [
    "account type", "type of account", "account type / product choosen", "product choosen", "product chosen",
    "product", "product name", "scheme", "acc type", "a/c type",
    "asaan account", "assan account", "current account", "saving account", "savings account", "اکاؤنٹ کی قسم",
  ],
  currency: ["currency", "ccy", "curr", "account currency", "کرنسی"],
  opening_date: ["opening date", "account opening date", "date of opening", "a/c opening date", "date op", "acct opening date"],
  branch_code: ["branch code", "br code", "br cd", "branch no", "branch number", "branch #", "br no", "برانچ کوڈ"],
  branch_name: ["branch name", "br name", "opening branch", "name of branch", "برانچ کا نام"],
  branch: ["branch", "برانچ"],
  opening_officer: ["opening officer", "account opening officer", "officer", "officer name", "prepared by", "verified by", "checked by"],
  zakat_exempted: ["zakat", "zkt", "zakat exempt", "zakat exempted", "cz 50", "cz50", "زکوٰۃ"],
  next_of_kin_name: ["next of kin", "nok", "nok name", "nominee", "nominee name", "kin name", "emergency contact name", "waris ka naam"],
  next_of_kin_cnic: ["next of kin cnic", "nok cnic", "nominee cnic", "nok id"],
  next_of_kin_relation: ["next of kin relation", "nok relation", "nominee relation", "relationship", "relation", "waris se rishta", "رشتہ"],
  next_of_kin_contact: ["next of kin contact", "nok contact", "nok mobile", "nominee contact", "nominee mobile"],
  mandate_of_account: ["mandate of account", "account mandate", "mandate", "mode of operation", "operating instructions", "operation mode", "acct mandate", "a/c mandate"],
  remitter_name: ["remitter name", "name of remitter", "sender name", "remitter"],
  remitter_cnic: ["remitter cnic", "cnic of remitter", "sender cnic", "remitter id"],
  remitter_address: ["remitter address", "address of remitter", "sender address", "remitter adress"],
  remitter_relationship: ["remitter relationship", "remitter relation", "relation with remitter", "relationship with remitter", "relation to remitter"],
  remitter_country: ["remitter country", "sender country", "country of remittance", "sending country"],
  remitter_contact: ["remitter contact", "remitter phone", "remitter mobile", "sender phone", "sender mobile"],
  funds_provider_name: ["name of funds provider", "funds provider name", "fund provider name", "provider name", "funds provider"],
  funds_provider_cnic: ["cnic of funds provider", "funds provider cnic", "fund provider cnic", "provider cnic"],
  funds_provider_father_name: ["father name of funds provider", "funds provider father name", "provider father name", "father/husband of funds provider"],
  funds_provider_address: ["address of funds provider", "adress of funds provider", "funds provider address", "provider address"],
  funds_provider_mobile: ["mobile of funds provider", "phone of funds provider", "funds provider mobile", "funds provider phone", "provider contact"],
  funds_provider_capacity: ["in capacity of", "capacity of funds provider", "provider capacity", "capacity"],
  funds_provider_relation: ["relation with funds provider", "relationship with funds provider", "funds provider relation", "funds provider relationship"],
  funds_from: ["funds from", "fund from"],
  debit_card: ["debit card", "atm card", "atm", "card preference", "card type"],
  name_on_debit_card: ["name on debit card", "card name", "name on card"],
  cheque_book: ["cheque book", "check book", "chq book", "cheque book required"],
  fatca_status: ["fatca", "fatca status", "us indicia"],
  pep_exposed: ["pep", "pep exposed", "politically exposed", "politically exposed person"],
  ntn: ["ntn", "national tax number", "tax number", "filer status", "tax status", "tin"],
};

export const CONFLICTING_TOKEN_PAIRS: [string[], string[]][] = [
  [["title", "titl"], ["no", "num", "number", "nmbr"]],
  [["name"], ["cnic", "nic", "no", "number"]],
  [["present", "current", "mailing", "correspondence"], ["permanent", "perm"]],
  [["city", "town", "tehsil"], ["identity", "cnic", "address", "street"]],
  [["issue", "issued", "issuance"], ["expiry", "expired", "expiration", "exp", "valid"]],
  [["debit"], ["credit"]],
  [["father", "husband", "guardian", "walid", "shohar"], ["mother", "walida", "maiden"]],
  [["applicant", "customer", "holder"], ["kin", "nominee", "nok", "waris"]],
  [["opening"], ["birth", "dob"]],
  [["email", "mail"], ["address", "residential", "permanent"]],
  [["branch", "br"], ["title", "cnic", "birth"]],
  [["cnic", "nic", "snic", "nicop", "poc", "bform", "national", "identity", "shanakhti"], ["passport", "visa", "license", "licence", "ntn", "tin", "tax"]],
  [["passport", "visa"], ["license", "licence", "ntn", "tin", "tax", "iban", "account"]],
  [["account", "ac", "acc", "acct", "cif"], ["iban", "swift", "bic", "cnic", "nic", "passport", "mobile", "phone", "cell", "tel", "email"]],
  [["iban"], ["cnic", "nic", "passport", "mobile", "phone", "cell", "tel", "ntn", "tin", "email"]],
  [["mobile", "cell", "phone", "tel", "telephone", "fax", "contact"], ["email", "mail", "cnic", "nic", "passport", "iban", "ntn", "tin"]],
  [["swift", "bic"], ["iban", "account", "cnic", "mobile", "phone"]],
  [["ntn", "tin"], ["iban", "account", "mobile", "phone", "cnic", "passport"]],
  [["residency", "resident", "residential"], ["nationality", "citizenship"]],
  [["cnic", "nic", "snic", "nicop", "identity", "shanakhti"], ["gender", "sex", "jins", "marital", "religion"]],
  [["signature", "sign", "thumb", "stamp", "witness"], ["account", "title", "name", "type", "branch", "iban", "cnic"]],
  [["business", "company", "firm", "shop", "employer", "organization", "org"], ["title", "father", "mother", "kin", "nominee"]],
  [["operating", "instruction", "instructions", "mandate", "marital"], ["designation", "desig", "rank", "post", "job"]],
  [["provider", "beneficial"], ["father", "mother", "kin", "nominee", "branch", "employer"]],
  [["job", "designation", "desig", "post", "rank", "position"], ["account", "ac", "acc", "acct"]],
  [["place", "city", "town", "tehsil", "district"], ["date", "dob", "issue", "expiry", "expired", "valid"]],
  [["product", "scheme", "category"], ["customer", "applicant", "holder", "father", "mother", "kin", "nominee"]],
  [["branch", "bank", "br"], ["customer", "applicant", "holder", "father", "mother", "present", "permanent", "residential", "home"]],
  [["officer", "manager", "prepared", "checked", "verified", "approved"], ["customer", "applicant", "holder", "father", "mother", "title"]],
  [["business", "company", "firm", "shop", "employer", "office"], ["present", "permanent", "home", "residential"]],
  [["source", "funds", "income", "salary", "turnover"], ["cnic", "nic", "identity", "address", "city", "title", "father", "mother"]],
  [["father", "husband", "guardian", "mother", "walid", "walida", "shohar"], ["account", "title", "branch", "cnic"]],
  [["landline", "ptcl", "fax"], ["email", "mail", "cnic", "address"]],
  [["opening", "opened", "status", "category", "level", "mode", "mandate", "instruction", "instructions", "purpose", "currency", "ccy", "date", "dated"], ["number", "no", "num", "nmbr"]],
  [["operating", "operation", "instruction", "instructions", "mandate", "mode", "level", "category", "status"], ["opening", "opened", "date", "dated", "officer"]],
  [["joining", "incorporation", "registration", "established", "establishment", "expiry", "issue", "issuance", "birth", "dob", "maturity", "renewal", "effective", "approval", "print", "posting", "transaction"], ["opening", "opened"]],
  [["swift", "bic"], ["branch", "br", "code", "iban", "account", "cnic", "mobile", "phone"]],
  [["ntn", "tin", "tax", "filer"], ["nationality", "citizenship", "country", "name", "title", "branch"]],
  [["email", "mail"], ["branch", "employer", "business", "office", "present", "permanent", "residential", "home"]],
  [["product", "scheme", "plan"], ["occupation", "job", "employment", "profession", "designation", "employer"]],
  [["branch", "bank", "br"], ["email", "mail", "swift", "bic"]],
  [["card", "atm"], ["account", "branch", "email", "address"]],
  [["valid", "validity", "upto", "till", "until", "exp", "expir", "expiry", "expired", "expiration", "issue", "issued", "issuance", "doi", "doe"], ["name", "title"]],
  [["title", "titl"], ["opening", "opened", "date", "dated", "branch", "br", "code", "cd", "cif", "cnic", "nic", "iban", "mobile", "phone", "email", "address", "type", "currency", "ccy", "status", "purpose", "mandate", "operating", "instructions", "mode"]],
  [["mandate", "operating", "instructions", "mode"], ["title", "titl", "name", "holder", "applicant", "customer", "cnic", "number", "opening"]],
  [["relationship", "relation", "rishta"], ["name", "title", "cnic", "address", "mobile", "phone", "email"]],
  [["remitter", "sender"], ["applicant", "customer", "holder", "father", "mother", "title", "nationality", "citizenship"]],
  [["funds", "provider"], ["applicant", "customer", "holder", "undertaking", "undertakings", "declaration", "nationality"]],
  [["other", "alternate", "alt", "secondary", "additional", "2nd", "second", "extra"], ["primary", "first", "1st"]],
  [["office", "work", "business", "off"], ["residence", "res", "home", "landline", "ptcl"]],
  [["opening", "opened"], ["title", "titl", "name", "holder", "applicant", "customer", "city", "cnic", "nic", "iban", "number", "no", "num", "type", "purpose", "currency", "ccy"]],
  [["code", "cd"], ["name", "title", "address", "adress", "addr"]],
  [["doi"], ["dob", "doe", "pob", "birth", "expiry", "exp", "expired", "expiration", "valid", "validity", "upto", "till", "until"]],
  [["doe", "exp", "expiry", "expired", "expiration", "valid", "validity", "upto", "till", "until"], ["dob", "doi", "pob", "birth", "issue", "issued", "issuance"]],
  [["business", "bus", "company", "firm", "shop", "employer", "office", "work", "workplace", "factory", "commercial", "branch"], ["present", "permanent", "perm", "home", "residential", "res", "mailing", "current", "correspondence"]],
  [["undertaking", "undertakings", "declaration", "declarations", "disclaimer", "terms"], ["address", "adress", "addr", "provider", "funds", "remitter", "name", "father", "mother", "cnic", "mobile", "phone", "branch", "account"]],
  [["religion", "faith", "mazhab"], ["expected", "credit", "debit", "transaction", "transactions", "turnover", "count", "no", "number", "limit", "amount", "monthly", "annual", "income", "salary", "balance"]],
  [["currency", "ccy", "curr"], ["primary", "id", "identity", "document", "doc", "cnic", "snic", "nic", "passport", "license", "licence", "ntn", "tin", "address", "name"]],
  [["status", "residency"], ["address", "adress", "addr", "street", "pata", "mailing", "postal"]],
  [["transactions", "transaction", "txn", "txns"], ["turnover", "income", "salary", "amount"]],
];

const GENERIC_HEAD_TOKENS = new Set([
  "account", "ac", "acc", "acct", "code", "date", "dated", "number", "num", "no", "nmbr",
  "id", "name", "type", "status", "address", "adress", "city", "mode", "level", "card",
  "bank", "branch", "br", "detail", "details", "info", "information", "tax", "national",
  "title", "value", "amount", "copy", "holder", "customer", "applicant", "client", "form",
  "period", "limit", "category", "office", "employer", "business", "product", "opening",
]);

let loadedPack: SemanticPackJson | null = null;
let loadPromise: Promise<{ loaded: boolean; sizeBytes: number; vocabCount: number }> | null = null;
let loadedSizeBytes = 0;

let citySet = new Set<string>([
  "karachi", "lahore", "islamabad", "rawalpindi", "faisalabad", "multan", "peshawar",
  "quetta", "sialkot", "gujranwala", "hyderabad", "bahawalpur", "sargodha", "sukkur",
  "sadiqabad", "rahim yar khan", "gujrat", "jhelum", "abbottabad", "mardan",
]);
let bankSet = new Set<string>([
  "national bank of pakistan", "nbp", "habib bank", "hbl", "mcb", "ubl", "meezan bank",
  "bank alfalah", "allied bank", "bank al habib", "faysal bank", "js bank", "askari bank",
]);
let occupationSet = new Set<string>([
  "salaried", "business", "self employed", "farmer", "engineer", "doctor", "teacher",
  "government servant", "housewife", "retired", "student", "lawyer", "accountant",
]);
let honorificSet = new Set<string>([
  "mr", "mrs", "ms", "miss", "mst", "dr", "engr", "prof", "syed", "haji", "hafiz",
]);

interface ConflictMasks {
  onlyALo: number;
  onlyBLo: number;
  onlyAHi: number;
  onlyBHi: number;
}

const CONFLICT_TOKEN_MAP = new Map<string, { aLo: number; bLo: number; aHi: number; bHi: number }>();
for (let idx = 0; idx < CONFLICTING_TOKEN_PAIRS.length; idx++) {
  const [groupA, groupB] = CONFLICTING_TOKEN_PAIRS[idx];
  const isHi = idx >= 30;
  const bit = 1 << (isHi ? idx - 30 : idx);
  for (const tok of groupA) {
    let entry = CONFLICT_TOKEN_MAP.get(tok);
    if (!entry) {
      entry = { aLo: 0, bLo: 0, aHi: 0, bHi: 0 };
      CONFLICT_TOKEN_MAP.set(tok, entry);
    }
    if (isHi) entry.aHi |= bit;
    else entry.aLo |= bit;
  }
  for (const tok of groupB) {
    let entry = CONFLICT_TOKEN_MAP.get(tok);
    if (!entry) {
      entry = { aLo: 0, bLo: 0, aHi: 0, bHi: 0 };
      CONFLICT_TOKEN_MAP.set(tok, entry);
    }
    if (isHi) entry.bHi |= bit;
    else entry.bLo |= bit;
  }
}

function computeConflictMasks(words: string[]): ConflictMasks {
  let inALo = 0;
  let inBLo = 0;
  let inAHi = 0;
  let inBHi = 0;
  for (let i = 0; i < words.length; i++) {
    const m = CONFLICT_TOKEN_MAP.get(words[i]);
    if (m) {
      inALo |= m.aLo;
      inBLo |= m.bLo;
      inAHi |= m.aHi;
      inBHi |= m.bHi;
    }
  }
  return {
    onlyALo: inALo & ~inBLo,
    onlyBLo: inBLo & ~inALo,
    onlyAHi: inAHi & ~inBHi,
    onlyBHi: inBHi & ~inAHi,
  };
}

function hasConflictMaskOverlap(a: ConflictMasks, b: ConflictMasks): boolean {
  return (
    ((a.onlyALo & b.onlyBLo) |
      (a.onlyBLo & b.onlyALo) |
      (a.onlyAHi & b.onlyBHi) |
      (a.onlyBHi & b.onlyAHi)) !== 0
  );
}

function computeAsciiCharMask(s: string): number {
  let mask = 0;
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code >= 97 && code <= 122) mask |= 1 << ((code - 97) & 30);
    else if (code >= 48 && code <= 57) mask |= 1 << 26;
    else if (code > 127) return -1; // Non-ASCII (e.g. Urdu): skip bitmask shortcut
  }
  return mask;
}

interface CanonicalPhraseResult {
  normalized: string;
  expanded: string;
  tokens: string[];
  meaningfulTokens: string[];
  meaningfulCharMasks: number[];
  initialism: string;
  rawWords: string[];
  tokenConflicts: ConflictMasks;
  rawConflicts: ConflictMasks;
  isIbanLike: boolean;
  wholeCharMask: number;
}

interface FieldEvalPlan {
  canFieldId: CanonicalPhraseResult;
  candidates: { raw: string; can: CanonicalPhraseResult }[];
}

const MAX_SEMANTIC_CACHE = 4000;
const normalizeBasicCache = new Map<string, string>();
const canonicalizeCache = new Map<string, CanonicalPhraseResult>();
const embedPhraseCache = new Map<string, Float64Array | null>();
const fieldEvalPlanCache = new Map<string, FieldEvalPlan>();
const customSynonymIndexCache = new WeakMap<
  CustomSynonymEntry[],
  Map<string, { norm: string; phrase: string; targetLabel: string }[]>
>();

function lruGet<K, V>(cache: Map<K, V>, key: K): V | undefined {
  if (!cache.has(key)) return undefined;
  const val = cache.get(key) as V;
  cache.delete(key);
  cache.set(key, val);
  return val;
}

function lruSet<K, V>(cache: Map<K, V>, key: K, val: V, max = MAX_SEMANTIC_CACHE): void {
  if (cache.has(key)) cache.delete(key);
  else if (cache.size >= max) {
    const first = cache.keys().next().value;
    if (first !== undefined) cache.delete(first);
  }
  cache.set(key, val);
}

function hydratePack(pack: SemanticPackJson, sizeBytes: number): void {
  loadedPack = pack;
  loadedSizeBytes = sizeBytes;
  canonicalizeCache.clear();
  embedPhraseCache.clear();
  fieldEvalPlanCache.clear();
  if (pack.gazetteer?.cities?.length) citySet = new Set(pack.gazetteer.cities);
  if (pack.gazetteer?.banks?.length) bankSet = new Set(pack.gazetteer.banks);
  if (pack.gazetteer?.occupations?.length) occupationSet = new Set(pack.gazetteer.occupations);
  if (pack.gazetteer?.honorifics?.length) honorificSet = new Set(pack.gazetteer.honorifics);
}

/**
 * Loads the ~1.4 MB offline semantic vector & gazetteer pack cleanly in browser,
 * Electron portable build, or Node test runners. Always resolves gracefully.
 */
export async function initSemanticBrain(): Promise<{
  loaded: boolean;
  sizeBytes: number;
  vocabCount: number;
}> {
  if (loadedPack) {
    return {
      loaded: true,
      sizeBytes: loadedSizeBytes,
      vocabCount: Object.keys(loadedPack.vocabVectors || {}).length,
    };
  }
  if (loadPromise) return loadPromise;

  loadPromise = (async () => {
    try {
      if (typeof fetch !== "undefined" && typeof window !== "undefined") {
        const base =
          typeof import.meta !== "undefined" &&
          (import.meta as { env?: { BASE_URL?: string } }).env?.BASE_URL
            ? (import.meta as { env?: { BASE_URL?: string } }).env!.BASE_URL!
            : "./";
        const cleanBase = base.endsWith("/") ? base : `${base}/`;
        const resp = await fetch(`${cleanBase}ai-pack/semantic-brain-v1.json`);
        if (resp.ok) {
          const text = await resp.text();
          const parsed = JSON.parse(text) as SemanticPackJson;
          hydratePack(parsed, text.length);
          return {
            loaded: true,
            sizeBytes: text.length,
            vocabCount: Object.keys(parsed.vocabVectors || {}).length,
          };
        }
      }
    } catch {
      // Fallback gracefully below
    }

    // Node/tsx environment fallback (for deterministic CLI tests)
    try {
      const nodeRequire = (0, eval)("require") as (id: string) => unknown;
      const fsMod = nodeRequire("fs") as { existsSync: (p: string) => boolean; readFileSync: (p: string, enc: string) => string };
      const pathMod = nodeRequire("path") as { resolve: (...p: string[]) => string };
      const candidate = pathMod.resolve(process.cwd(), "public/ai-pack/semantic-brain-v1.json");
      if (fsMod.existsSync(candidate)) {
        const text = fsMod.readFileSync(candidate, "utf8");
        const parsed = JSON.parse(text) as SemanticPackJson;
        hydratePack(parsed, Buffer.byteLength(text, "utf8"));
        return {
          loaded: true,
          sizeBytes: Buffer.byteLength(text, "utf8"),
          vocabCount: Object.keys(parsed.vocabVectors || {}).length,
        };
      }
    } catch {
      // Ignore in browser sandboxes
    }

    return { loaded: false, sizeBytes: 0, vocabCount: 0 };
  })();

  return loadPromise;
}

export function getSemanticBrainStatus(): {
  loaded: boolean;
  sizeBytes: number;
  vocabCount: number;
  gazetteerCount: number;
} {
  return {
    loaded: Boolean(loadedPack),
    sizeBytes: loadedSizeBytes,
    vocabCount: loadedPack ? Object.keys(loadedPack.vocabVectors || {}).length : Object.keys(FALLBACK_ACRONYMS).length,
    gazetteerCount: citySet.size + bankSet.size + occupationSet.size + honorificSet.size,
  };
}

// ---------- Persistence: Custom Synonyms & AI Mini Tools Config ----------

export function loadCustomSynonyms(): CustomSynonymEntry[] {
  try {
    const raw = localStorage.getItem(CUSTOM_SYNONYMS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveCustomSynonyms(items: CustomSynonymEntry[]): void {
  try {
    localStorage.setItem(CUSTOM_SYNONYMS_KEY, JSON.stringify(items));
  } catch {
    // Ignore storage quota errors cleanly
  }
}

export function upsertCustomSynonym(
  existing: CustomSynonymEntry[],
  params: {
    phrase: string;
    targetKey: string;
    targetLabel: string;
    origin: CustomSynonymEntry["origin"];
  }
): { list: CustomSynonymEntry[]; added: CustomSynonymEntry | null } {
  const cleanPhrase = params.phrase.replace(/\s+/g, " ").trim();
  const norm = normalizeBasic(cleanPhrase);
  if (!norm || norm.length < 2 || !params.targetKey) {
    return { list: existing, added: null };
  }

  const idx = existing.findIndex(
    (s) => normalizeBasic(s.phrase) === norm && s.targetKey === params.targetKey
  );
  const now = new Date().toISOString();

  if (idx >= 0) {
    const updatedItem: CustomSynonymEntry = {
      ...existing[idx],
      phrase: cleanPhrase,
      targetLabel: params.targetLabel || existing[idx].targetLabel,
      useCount: (existing[idx].useCount || 0) + 1,
    };
    const nextList = existing.map((s, i) => (i === idx ? updatedItem : s));
    return { list: nextList, added: updatedItem };
  }

  const newEntry: CustomSynonymEntry = {
    id: `syn-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    phrase: cleanPhrase,
    targetKey: params.targetKey,
    targetLabel: params.targetLabel,
    origin: params.origin,
    createdAt: now,
    useCount: 1,
  };
  return { list: [newEntry, ...existing].slice(0, 400), added: newEntry };
}

export function loadAiMiniToolsConfig(): AiMiniToolsConfig {
  try {
    const raw = localStorage.getItem(AI_CONFIG_KEY);
    if (!raw) return DEFAULT_AI_TOOLS_CONFIG;
    return { ...DEFAULT_AI_TOOLS_CONFIG, ...JSON.parse(raw) };
  } catch {
    return DEFAULT_AI_TOOLS_CONFIG;
  }
}

export function saveAiMiniToolsConfig(cfg: AiMiniToolsConfig): void {
  try {
    localStorage.setItem(AI_CONFIG_KEY, JSON.stringify(cfg));
  } catch {
    // Ignore cleanly
  }
}

// ---------- Normalization, Acronym Expansion & Initialisms ----------

export function normalizeBasic(raw: string): string {
  const cached = lruGet(normalizeBasicCache, raw);
  if (cached !== undefined) return cached;
  const normalized = normalizeForMatching(raw)
    .toLowerCase()
    .replace(/\b(?:[a-z]\.){1,}[a-z]\.?/g, (m) => m.replace(/\./g, "")) // c.n.i.c -> cnic, d.o.b -> dob
    .replace(/[:?()\[\]{}/\\.,;_#*]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  lruSet(normalizeBasicCache, raw, normalized);
  return normalized;
}

const CORE_CONCEPT_NORM_SETS: Record<string, Set<string>> = Object.fromEntries(
  Object.entries(CORE_CONCEPT_CLUSTERS).map(([key, phrases]) => [
    key,
    new Set(phrases.map((p) => normalizeBasic(p)).filter(Boolean)),
  ])
);

function getIndexedSynonyms(
  customSynonyms: CustomSynonymEntry[],
  targetKey?: string
): { norm: string; phrase: string; targetLabel: string }[] {
  if (!targetKey || customSynonyms.length === 0) return [];
  let byKey = customSynonymIndexCache.get(customSynonyms);
  if (!byKey) {
    byKey = new Map();
    for (const syn of customSynonyms) {
      const norm = normalizeBasic(syn.phrase);
      if (!norm) continue;
      let list = byKey.get(syn.targetKey);
      if (!list) {
        list = [];
        byKey.set(syn.targetKey, list);
      }
      list.push({ norm, phrase: syn.phrase, targetLabel: syn.targetLabel });
    }
    customSynonymIndexCache.set(customSynonyms, byKey);
  }
  return byKey.get(targetKey) ?? [];
}

export function canonicalizePhrase(raw: string): CanonicalPhraseResult {
  const cached = lruGet(canonicalizeCache, raw);
  if (cached !== undefined) return cached;

  const normalized = normalizeBasic(raw);
  if (!normalized) {
    const emptyMasks: ConflictMasks = { onlyALo: 0, onlyBLo: 0, onlyAHi: 0, onlyBHi: 0 };
    const empty: CanonicalPhraseResult = {
      normalized: "",
      expanded: "",
      tokens: [],
      meaningfulTokens: [],
      meaningfulCharMasks: [],
      initialism: "",
      rawWords: [],
      tokenConflicts: emptyMasks,
      rawConflicts: emptyMasks,
      isIbanLike: false,
      wholeCharMask: 0,
    };
    lruSet(canonicalizeCache, raw, empty);
    return empty;
  }

  const cachedNorm = normalized !== raw ? lruGet(canonicalizeCache, normalized) : undefined;
  if (cachedNorm !== undefined) {
    lruSet(canonicalizeCache, raw, cachedNorm);
    return cachedNorm;
  }

  const acronymDict = loadedPack?.acronyms || FALLBACK_ACRONYMS;
  const rawTokens = normalized.split(" ").filter(Boolean);

  // Check bigram contractions like "a c" -> "account", "s o" -> "son of father name"
  const expandedTokens: string[] = [];
  for (let i = 0; i < rawTokens.length; i++) {
    const t = rawTokens[i];
    const next = rawTokens[i + 1];
    if (next) {
      const slashPair = `${t}/${next}`;
      const spacePair = `${t}${next}`;
      if (acronymDict[slashPair]) {
        expandedTokens.push(...acronymDict[slashPair].split(" "));
        i += 1;
        continue;
      }
      if ((t === "a" && next === "c") || (t === "br" && (next === "cd" || next === "no"))) {
        if (acronymDict[spacePair]) {
          expandedTokens.push(...acronymDict[spacePair].split(" "));
          i += 1;
          continue;
        }
      }
    }
    if (acronymDict[t]) {
      expandedTokens.push(...acronymDict[t].split(" "));
    } else {
      expandedTokens.push(t);
    }
  }

  const meaningfulTokens = expandedTokens.filter((t) => t.length >= 2 && !STOPWORDS.has(t));
  const finalMeaningful = meaningfulTokens.length > 0 ? meaningfulTokens : expandedTokens;
  const meaningfulCharMasks = finalMeaningful.map((t) => computeAsciiCharMask(t));
  const initialismSource = expandedTokens.filter((t) => /^[a-z]{2,}$/.test(t) && !STOPWORDS.has(t));
  const initialism =
    initialismSource.length >= 2 && initialismSource.length <= 6
      ? initialismSource.map((w) => w[0]).join("")
      : "";
  const expanded = expandedTokens.join(" ");

  const result: CanonicalPhraseResult = {
    normalized,
    expanded,
    tokens: expandedTokens,
    meaningfulTokens: finalMeaningful,
    meaningfulCharMasks,
    initialism,
    rawWords: rawTokens,
    tokenConflicts: computeConflictMasks(expandedTokens),
    rawConflicts: computeConflictMasks(rawTokens),
    isIbanLike: rawTokens.includes("iban") || expanded.includes("international bank account"),
    wholeCharMask: computeAsciiCharMask(normalized),
  };
  lruSet(canonicalizeCache, raw, result);
  if (normalized !== raw) lruSet(canonicalizeCache, normalized, result);
  return result;
}

function jaroWinkler(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const maxDist = Math.max(0, Math.floor(Math.max(a.length, b.length) / 2) - 1);
  const aMatched = new Array<boolean>(a.length).fill(false);
  const bMatched = new Array<boolean>(b.length).fill(false);
  let matches = 0;
  for (let i = 0; i < a.length; i++) {
    const start = Math.max(0, i - maxDist);
    const end = Math.min(i + maxDist + 1, b.length);
    for (let j = start; j < end; j++) {
      if (bMatched[j] || a[i] !== b[j]) continue;
      aMatched[i] = true;
      bMatched[j] = true;
      matches += 1;
      break;
    }
  }
  if (matches === 0) return 0;
  let transpositions = 0;
  let k = 0;
  for (let i = 0; i < a.length; i++) {
    if (!aMatched[i]) continue;
    while (!bMatched[k]) k += 1;
    if (a[i] !== b[k]) transpositions += 1;
    k += 1;
  }
  const m = matches;
  const jaro = (m / a.length + m / b.length + (m - transpositions / 2) / m) / 3;
  let prefix = 0;
  for (let i = 0; i < Math.min(4, a.length, b.length); i++) {
    if (a[i] === b[i]) prefix += 1;
    else break;
  }
  return jaro + prefix * 0.1 * (1 - jaro);
}

// ---------- 32-Axis Vector Semantic Similarity ----------

function embedPhrase(phraseTokens: string[], normalized: string): Float64Array | null {
  if (!loadedPack) return null;
  const cacheKey = `${normalized}\0${phraseTokens.join(" ")}`;
  if (embedPhraseCache.has(cacheKey)) {
    return lruGet(embedPhraseCache, cacheKey) ?? null;
  }

  const vocab = loadedPack.vocabVectors;
  const trigrams = loadedPack.trigramVectors;
  const phrases = loadedPack.phraseContextWeights;
  const vec = new Float64Array(32);
  let totalWt = 0;

  if (phrases && phrases[normalized]) {
    const pv = phrases[normalized].v;
    for (let i = 0; i < 32; i++) vec[i] += pv[i] * 2.0;
    totalWt += 2.0;
  }

  for (let idx = 0; idx < phraseTokens.length; idx++) {
    const tok = phraseTokens[idx];
    const nextTok = phraseTokens[idx + 1];
    if (nextTok && phrases?.[`${tok} ${nextTok}`]) {
      const pv = phrases[`${tok} ${nextTok}`].v;
      for (let i = 0; i < 32; i++) vec[i] += pv[i] * 1.5;
      totalWt += 1.5;
    }

    const vv = vocab?.[tok];
    if (vv) {
      for (let i = 0; i < 32; i++) vec[i] += vv[i];
      totalWt += 1;
    } else if (trigrams && tok.length >= 3) {
      const padded = ` ${tok} `;
      const triSum = new Float64Array(32);
      let triHits = 0;
      for (let j = 0; j <= padded.length - 3; j++) {
        const tri = padded.slice(j, j + 3);
        const tv = trigrams[tri];
        if (tv) {
          for (let d = 0; d < 32; d++) triSum[d] += tv[d];
          triHits += 1;
        }
      }
      if (triHits > 0) {
        for (let d = 0; d < 32; d++) vec[d] += (triSum[d] / triHits) * 0.72;
        totalWt += 0.72;
      }
    }
  }

  const out = totalWt === 0 ? null : vec;
  lruSet(embedPhraseCache, cacheKey, out);
  return out;
}

function vectorCosineScore(a: Float64Array, b: Float64Array): number {
  let dot = 0;
  let normA = 0;
  let normB = 0;
  for (let i = 0; i < 32; i++) {
    dot += a[i] * b[i];
    normA += a[i] * a[i];
    normB += b[i] * b[i];
  }
  if (normA === 0 || normB === 0) return 0;
  const cos = dot / (Math.sqrt(normA) * Math.sqrt(normB));
  if (cos <= 0.45) return 0;
  return Math.min(93, Math.round(58 + cos * 35));
}

// ---------- Public Semantic Matching & Explanation API ----------

export interface SemanticMatchResult {
  score: number;
  mechanism:
    | "custom-synonym"
    | "exact"
    | "acronym"
    | "concept-cluster"
    | "vector-semantic"
    | "fuzzy"
    | "substring"
    | "conflict-blocked"
    | "none";
  reason: string;
}

function scoreCanonicalLabelPair(
  pdfLabel: string,
  canA: CanonicalPhraseResult,
  pdfHasSlash: boolean,
  targetCandidate: string,
  canB: CanonicalPhraseResult,
  targetKey?: string,
  customSynonyms: CustomSynonymEntry[] = [],
  mode: AiMiniToolsConfig["matchingMode"] = "balanced",
  skipCustomSynonymCheck = false
): SemanticMatchResult {
  if (!canA.normalized || !canB.normalized) {
    return { score: 0, mechanism: "none", reason: "" };
  }

  // 0. Instant user-taught custom synonyms for targetKey
  if (!skipCustomSynonymCheck) {
    const keySynonyms = getIndexedSynonyms(customSynonyms, targetKey);
    if (keySynonyms.length > 0) {
      for (const syn of keySynonyms) {
        if (syn.norm === canA.normalized) {
          return {
            score: 99,
            mechanism: "custom-synonym",
            reason: `Taught synonym · "${pdfLabel}" → "${syn.targetLabel}"`,
          };
        }
        if (syn.norm.length >= 4 && jaroWinkler(syn.norm, canA.normalized) >= 0.91) {
          return {
            score: 95,
            mechanism: "custom-synonym",
            reason: `Taught synonym · "${pdfLabel}" ≈ "${syn.phrase}"`,
          };
        }
      }
    }
  }

  // 1. Exact literal normalization
  if (canA.normalized === canB.normalized) {
    return {
      score: 100,
      mechanism: "exact",
      reason: `Exact label match · "${pdfLabel}"`,
    };
  }

  // Guard against opposing semantic modifiers (Present vs Permanent, Title vs Number, etc.)
  if (
    hasConflictMaskOverlap(canA.tokenConflicts, canB.tokenConflicts) ||
    hasConflictMaskOverlap(canA.rawConflicts, canB.rawConflicts)
  ) {
    return { score: 0, mechanism: "conflict-blocked", reason: "" };
  }

  // Prevent expanded "IBAN" ("international bank account number") from colliding with plain "A/C No."
  if (canA.isIbanLike !== canB.isIbanLike && !pdfHasSlash) {
    return { score: 0, mechanism: "conflict-blocked", reason: "" };
  }

  // 2. Acronym & expanded form match ("cnic" <-> "computerized national identity card")
  if (canA.expanded && canA.expanded === canB.expanded) {
    return {
      score: 97,
      mechanism: "acronym",
      reason: `Acronym match · "${pdfLabel}" ↔ "${targetCandidate}"`,
    };
  }
  if (
    (canA.normalized.length >= 2 && canA.normalized === canB.initialism) ||
    (canB.normalized.length >= 2 && canB.normalized === canA.initialism)
  ) {
    return {
      score: 95,
      mechanism: "acronym",
      reason: `Initialism match · "${pdfLabel}" ↔ "${targetCandidate}"`,
    };
  }

  // Roman Urdu pack mapping shortcut
  if (targetKey && loadedPack?.romanUrduEquiv?.[canA.normalized] === targetKey) {
    return {
      score: 94,
      mechanism: "concept-cluster",
      reason: `Bilingual Roman-Urdu match · "${pdfLabel}"`,
    };
  }

  // 3. Shared core concept cluster hit (O(1) Set lookup)
  if (targetKey && CORE_CONCEPT_NORM_SETS[targetKey]) {
    const normSet = CORE_CONCEPT_NORM_SETS[targetKey];
    if (normSet.has(canA.normalized)) {
      return {
        score: 95,
        mechanism: "concept-cluster",
        reason: `Banking concept match · "${pdfLabel}"`,
      };
    }
    if (normSet.has(canA.expanded)) {
      return {
        score: 94,
        mechanism: "acronym",
        reason: `Expanded banking term · "${pdfLabel}"`,
      };
    }
  }

  // 4. Meaningful token overlap & Jaro-Winkler alignment (stopword-cleaned)
  const aM = canA.meaningfulTokens;
  const bM = canB.meaningfulTokens;
  const aMasks = canA.meaningfulCharMasks;
  const bMasks = canB.meaningfulCharMasks;
  if (aM.length > 0 && bM.length > 0) {
    let hits = 0;
    let nonGenericHits = 0;
    let jwSum = 0;
    for (let ai = 0; ai < aM.length; ai++) {
      const aw = aM[ai];
      const aMask = aMasks[ai];
      let best = 0;
      let matchedWord = "";
      for (let bi = 0; bi < bM.length; bi++) {
        const bw = bM[bi];
        if (aw === bw) {
          best = 1;
          matchedWord = bw;
          break;
        }
        if (aw.length >= 3 && bw.length >= 3) {
          const bMask = bMasks[bi];
          if (aMask !== -1 && bMask !== -1 && (aMask & bMask) === 0) continue;
          const jw = jaroWinkler(aw, bw);
          if (jw > best) {
            best = jw;
            matchedWord = bw;
          }
        }
      }
      if (best >= 0.82) {
        hits += 1;
        jwSum += best;
        if (!GENERIC_HEAD_TOKENS.has(aw) && !GENERIC_HEAD_TOKENS.has(matchedWord)) {
          nonGenericHits += 1;
        }
      }
    }
    const isOnlyGenericSingleHit =
      hits === 1 && nonGenericHits === 0 && (aM.length >= 2 || bM.length >= 2);
    const overlapRatio = hits / Math.max(aM.length, bM.length);
    if (!isOnlyGenericSingleHit && overlapRatio >= 0.5) {
      const avgQuality = jwSum / Math.max(1, hits);
      const tokenScore = Math.min(
        96,
        Math.round(52 + overlapRatio * 34 + (avgQuality - 0.82) * 50)
      );
      if (tokenScore >= 72) {
        return {
          score: tokenScore,
          mechanism: hits === aM.length && hits === bM.length ? "acronym" : "fuzzy",
          reason: `Word match · "${pdfLabel}" ↔ "${targetCandidate}"`,
        };
      }
    }
  }

  // 5. Substring match on concise labels
  if (
    canA.normalized.includes(canB.normalized) &&
    canB.normalized.length >= 4 &&
    aM.length <= 4 &&
    bM.length <= 4
  ) {
    return {
      score: Math.round(72 + (canB.normalized.length / canA.normalized.length) * 20),
      mechanism: "substring",
      reason: `Partial phrase · "${pdfLabel}" contains "${targetCandidate}"`,
    };
  }
  if (
    canB.normalized.includes(canA.normalized) &&
    canA.normalized.length >= 4 &&
    aM.length <= 4 &&
    bM.length <= 4
  ) {
    return {
      score: Math.round(66 + (canA.normalized.length / canB.normalized.length) * 20),
      mechanism: "substring",
      reason: `Short label · "${pdfLabel}" matches "${targetCandidate}"`,
    };
  }

  // 6. Multi-MB Offline Quantized 32-Axis Vector Semantic Similarity
  if (loadedPack) {
    const vecA = embedPhrase(canA.meaningfulTokens, canA.normalized);
    const vecB = embedPhrase(canB.meaningfulTokens, canB.normalized);
    if (vecA && vecB) {
      const semScore = vectorCosineScore(vecA, vecB);
      const minCutoff = mode === "strict" ? 88 : mode === "broad" ? 75 : 82;
      if (semScore >= minCutoff) {
        return {
          score: semScore,
          mechanism: "vector-semantic",
          reason: `Semantic AI (${semScore}%) · "${pdfLabel}" ≈ "${targetCandidate}"`,
        };
      }
    }
  }

  // 7. Full-string typo resilience fallback (e.g., "cnci" -> "cnic", "emial" -> "email")
  const lenA = canA.normalized.length;
  const lenB = canB.normalized.length;
  const minWholeLen = lenA < lenB ? lenA : lenB;
  const maxWholeLen = lenA > lenB ? lenA : lenB;
  if (
    minWholeLen >= 4 &&
    !canA.normalized.includes(" ") &&
    !canB.normalized.includes(" ") &&
    (canA.wholeCharMask === -1 || canB.wholeCharMask === -1 || (canA.wholeCharMask & canB.wholeCharMask) !== 0)
  ) {
    const jwThreshold = mode === "strict" ? 0.9 : mode === "broad" ? 0.8 : 0.85;
    const minRatio =
      canA.normalized.charCodeAt(0) === canB.normalized.charCodeAt(0)
        ? 3 * ((jwThreshold - 0.4) / 0.6) - 2
        : 3 * jwThreshold - 2;
    if (minWholeLen >= maxWholeLen * minRatio) {
      const wholeJw = jaroWinkler(canA.normalized, canB.normalized);
      if (wholeJw >= jwThreshold) {
        const fuzzyVal = Math.round(wholeJw * 92);
        return {
          score: fuzzyVal,
          mechanism: "fuzzy",
          reason: `Typo-tolerant match · "${pdfLabel}" ≈ "${targetCandidate}"`,
        };
      }
    }
  }

  return { score: 0, mechanism: "none", reason: "" };
}

function getFieldEvalPlan(
  fieldKey: string,
  fieldLabel: string,
  anchors: string[]
): FieldEvalPlan {
  const planKey = `${fieldKey}\0${fieldLabel}\0${anchors.join("\u0001")}`;
  let plan = fieldEvalPlanCache.get(planKey);
  if (plan) return plan;

  const canFieldId = canonicalizePhrase(`${fieldLabel} ${fieldKey.replace(/_/g, " ")}`);
  const seen = new Set<string>();
  const candidates: { raw: string; can: CanonicalPhraseResult }[] = [];
  const addCand = (raw: string) => {
    const trimmed = raw.trim();
    if (trimmed && !seen.has(trimmed)) {
      seen.add(trimmed);
      candidates.push({ raw: trimmed, can: canonicalizePhrase(trimmed) });
    }
  };
  addCand(fieldLabel);
  addCand(fieldKey.replace(/_/g, " "));
  for (const a of anchors) addCand(a);
  const cluster = CORE_CONCEPT_CLUSTERS[fieldKey];
  if (cluster) {
    const limit = Math.min(12, cluster.length);
    for (let i = 0; i < limit; i++) addCand(cluster[i]);
  }
  plan = { canFieldId, candidates };
  if (fieldEvalPlanCache.size >= 512) fieldEvalPlanCache.clear();
  fieldEvalPlanCache.set(planKey, plan);
  return plan;
}

export function explainFieldToLabel(
  fieldKey: string,
  fieldLabel: string,
  anchors: string[] = [],
  pdfLabel = "",
  customSynonyms: CustomSynonymEntry[] = [],
  mode: AiMiniToolsConfig["matchingMode"] = "balanced"
): SemanticMatchResult {
  const safePdf = pdfLabel || "";
  const canPdf = canonicalizePhrase(safePdf);
  const lowRaw = safePdf.replace(/[:：=?\s]+$/g, "").trim().toLowerCase();
  if (
    fieldKey === "name_as_per_cnic" &&
    /\b(account|a\/?c|acct)\s+holder(\s+name)?\b/.test(lowRaw) &&
    !/(father|husband|mother|kin|nominee|business|company|firm|title|number|no\b|num)/.test(lowRaw)
  ) {
    return {
      score: 98,
      mechanism: "concept-cluster",
      reason: `Banking concept match · "${pdfLabel}" → Name as per CNIC`,
    };
  }
  if (
    fieldKey === "father_or_company" &&
    (/\b(father|company|organization|organisation|walid)\b/.test(lowRaw) ||
      lowRaw.includes("ولدیت") ||
      lowRaw.includes("کمپنی"))
  ) {
    return {
      score: 96,
      mechanism: "concept-cluster",
      reason: `Bilingual composite match · "${pdfLabel}"`,
    };
  }
  if (
    fieldKey === "cnic_or_tax_id" &&
    (/\b(cnic|nic|ntn|tin|tax\s*id|national\s*tax)\b/.test(lowRaw) ||
      lowRaw.includes("شناختی") ||
      lowRaw.includes("ٹیکس"))
  ) {
    return {
      score: 96,
      mechanism: "concept-cluster",
      reason: `Bilingual composite match · "${pdfLabel}"`,
    };
  }
  if (!canPdf.normalized) {
    return { score: 0, mechanism: "none", reason: "" };
  }

  // 0. Check explicit user-taught custom synonyms first (always honored for this field)
  const keySynonyms = getIndexedSynonyms(customSynonyms, fieldKey);
  if (keySynonyms.length > 0) {
    for (const syn of keySynonyms) {
      if (syn.norm === canPdf.normalized) {
        return {
          score: 99,
          mechanism: "custom-synonym",
          reason: `Taught synonym · "${pdfLabel}" → "${syn.targetLabel}"`,
        };
      }
      if (syn.norm.length >= 4 && jaroWinkler(syn.norm, canPdf.normalized) >= 0.91) {
        return {
          score: 95,
          mechanism: "custom-synonym",
          reason: `Taught synonym · "${pdfLabel}" ≈ "${syn.phrase}"`,
        };
      }
    }
  }

  const plan = getFieldEvalPlan(fieldKey, fieldLabel, anchors);

  // Guard field primary identity against opposing modifiers even if a generic anchor exists
  if (
    hasConflictMaskOverlap(canPdf.tokenConflicts, plan.canFieldId.tokenConflicts) ||
    hasConflictMaskOverlap(canPdf.rawConflicts, plan.canFieldId.rawConflicts)
  ) {
    return { score: 0, mechanism: "conflict-blocked", reason: "" };
  }

  const pdfHasSlash = pdfLabel.includes(" / ");
  let best: SemanticMatchResult = { score: 0, mechanism: "none", reason: "" };
  for (let i = 0; i < plan.candidates.length; i++) {
    const cand = plan.candidates[i];
    const hit = scoreCanonicalLabelPair(
      pdfLabel,
      canPdf,
      pdfHasSlash,
      cand.raw,
      cand.can,
      fieldKey,
      customSynonyms,
      mode,
      true
    );
    if (hit.score > best.score) {
      best = hit;
    }
    if (best.score >= 99) break;
  }
  return best;
}

// ---------- Value Entity Classifier & Gazetteer Helper ----------

export type DetectedEntityKind =
  | "cnic"
  | "mobile"
  | "email"
  | "date"
  | "city"
  | "bank"
  | "occupation"
  | "gender"
  | "currency"
  | "amount"
  | "person_name"
  | "address"
  | "unknown";

export function classifyValueEntity(raw: string): DetectedEntityKind {
  const v = raw.trim();
  if (!v) return "unknown";
  const lower = v.toLowerCase();

  if (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v)) return "email";
  if (/^\d{5}-\d{7}-\d$/.test(v) || /^\d{13}$/.test(v)) return "cnic";
  if (/^(?:\+92|0092|0)3\d{2}[-\s]?\d{7}$/.test(v)) return "mobile";
  if (!/^\d{1,4}$/.test(v) && parseFlexibleDate(v)) {
    return "date";
  }
  if (/^(male|female|transgender|m|f)$/i.test(v)) return "gender";
  if (/^(pkr|usd|eur|gbp|aed|sar)$/i.test(v)) return "currency";
  if (citySet.has(lower)) return "city";
  if (bankSet.has(lower) || Array.from(bankSet).some((b) => b.length >= 5 && lower.includes(b))) {
    return "bank";
  }
  if (occupationSet.has(lower)) return "occupation";
  if (/^(?:rs\.?|pkr)?\s*\d{1,3}(?:,\d{3})+(?:\.\d{2})?$/i.test(v)) return "amount";
  if (
    /\b(?:house|plot|street|st\.?|mohallah|colony|sector|phase|block|tehsil|distt|district|road|ave)\b/i.test(v)
  ) {
    return "address";
  }
  const words = lower.split(/\s+/).filter(Boolean);
  if (
    words.length >= 2 &&
    words.length <= 5 &&
    !/\d/.test(v) &&
    (honorificSet.has(words[0].replace(".", "")) || /^[A-Za-z.\s]+$/.test(v))
  ) {
    return "person_name";
  }
  return "unknown";
}

// ---------- OCR Digit & Format Repair Doctor ----------

const OCR_CHAR_TO_DIGIT: Record<string, string> = {
  O: "0",
  o: "0",
  Q: "0",
  D: "0",
  I: "1",
  l: "1",
  "|": "1",
  Z: "2",
  z: "2",
  S: "5",
  s: "5",
  G: "6",
  B: "8",
};

function fixDigitsOnly(s: string): string {
  return s
    .split("")
    .map((ch) => OCR_CHAR_TO_DIGIT[ch] ?? ch)
    .join("");
}

export function suggestOcrDigitRepair(
  rawValue: string,
  fieldKey: string,
  fieldType: FieldType
): { repaired: string; reason: string } | null {
  const v = rawValue.trim();
  if (!v) return null;

  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic") {
    const fixed = fixDigitsOnly(v);
    const digits = fixed.replace(/\D/g, "");
    if (digits.length === 13) {
      const formatted = `${digits.slice(0, 5)}-${digits.slice(5, 12)}-${digits.slice(12)}`;
      if (formatted !== v) {
        return {
          repaired: formatted,
          reason:
            fixed !== v
              ? `OCR glyph fix & NADRA format (${formatted})`
              : `Format as 13-digit NADRA CNIC (${formatted})`,
        };
      }
    }
  }

  if (fieldKey === "mobile_no" || fieldKey === "next_of_kin_contact" || fieldType === "phone") {
    const fixed = fixDigitsOnly(v).replace(/[\s\-()]/g, "");
    let normalized = fixed;
    if (normalized.startsWith("+92")) normalized = `0${normalized.slice(3)}`;
    else if (normalized.startsWith("0092")) normalized = `0${normalized.slice(4)}`;
    if (/^03\d{9}$/.test(normalized) && normalized !== v) {
      return {
        repaired: normalized,
        reason: `Standardized Pakistan mobile format (${normalized})`,
      };
    }
  }

  if (fieldType === "date") {
    // Do not corrupt valid named-month, Excel serial, or Urdu dates
    if (parseFlexibleDate(v)) return null;
    const fixed = fixDigitsOnly(v).replace(/\./g, "/");
    if (fixed !== v && parseFlexibleDate(fixed)) {
      return {
        repaired: fixed,
        reason: `Repaired OCR characters inside date (${fixed})`,
      };
    }
  }

  return null;
}

// ---------- Interactive Phrase Sandbox Tester ----------

export interface PhraseTestHit {
  fieldKey: string;
  fieldLabel: string;
  excelHeader?: string;
  score: number;
  mechanism: SemanticMatchResult["mechanism"];
  reason: string;
}

export function testPhraseAgainstFields(
  phrase: string,
  fields: FieldRule[],
  customSynonyms: CustomSynonymEntry[] = [],
  mode: AiMiniToolsConfig["matchingMode"] = "balanced"
): PhraseTestHit[] {
  const clean = phrase.trim();
  if (!clean) return [];

  const hits: PhraseTestHit[] = [];
  for (const field of fields) {
    const res = explainFieldToLabel(
      field.key,
      field.label,
      field.anchors,
      clean,
      customSynonyms,
      mode
    );
    if (res.score >= 55) {
      hits.push({
        fieldKey: field.key,
        fieldLabel: field.label,
        excelHeader: field.excelHeader,
        score: res.score,
        mechanism: res.mechanism,
        reason: res.reason || `Semantic candidate (${res.score}%)`,
      });
    }
  }

  return hits.sort((a, b) => b.score - a.score).slice(0, 5);
}
