import type { AccountPacketType } from "./accountPacketRules";
import { ACCOUNT_PACKET_LABELS, detectAccountPacketType } from "./accountPacketRules";
import { classifyApplicantStatus, type ApplicantStatusProfile } from "./formContextReader";
import { parseFlexibleDate } from "./validation";

export interface HumanThought {
  id: string;
  severity: "error" | "warning" | "info";
  topic: "family" | "age-cnic" | "income" | "account-type" | "geography" | "phone";
  title: string;
  detail: string;
  fieldKey?: string;
  suggestion?: string;
}

export interface HumanReasoningReport {
  /** Plain-English 1-2 sentence banker's understanding of this customer & file */
  narrative: string;
  /** Account packet type the Human-AI recommends from combined life-stage & form logic */
  suggestedPacketType: AccountPacketType;
  /** Applicant profile inferred from age, occupation, and income */
  status: ApplicantStatusProfile;
  /** Family relationship cue if Funds Provider matches Father/Husband/Mother/NOK */
  inferredProviderRelation?: string;
  /** Structured step-by-step reasoning thoughts */
  thoughts: HumanThought[];
}

function norm(s: string): string {
  return s
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function digitsOnly(s: string): string {
  return s.replace(/\D/g, "");
}

function normalizePersonTokens(raw: string): string[] {
  return norm(raw)
    .split(" ")
    .filter(Boolean)
    .map((t) => (t === "m" || t === "md" || t === "mohd" || t === "mohammad" || t === "muhammed" ? "muhammad" : t))
    .filter((t) => t.length >= 2);
}

function namesMatch(a: string, b: string): boolean {
  const na = norm(a);
  const nb = norm(b);
  if (!na || !nb || na.length < 3 || nb.length < 3) return false;
  if (na === nb) return true;
  const ta = normalizePersonTokens(a);
  const tb = normalizePersonTokens(b);
  if (ta.length > 0 && tb.length > 0) {
    if (ta.join(" ") === tb.join(" ")) return true;
    if (ta.length >= 2 && tb.length >= 2) {
      const overlap = ta.filter((x) => tb.includes(x)).length;
      return overlap >= Math.min(ta.length, tb.length);
    }
  }
  return false;
}

/**
 * Offline Human-AI Reasoning Mind: thinks through the customer file like an
 * experienced bank officer — connecting age, CNIC dates, family relationships,
 * employment/dependency, income source, city/address, phones, and account type.
 */
export function reasonLikeHumanBankOfficer(
  values: Record<string, string>,
  opts?: {
    packetType?: AccountPacketType;
    isJointOrMinor?: boolean;
    activeFormSheetNames?: Set<string> | null;
  }
): HumanReasoningReport {
  const v = (k: string) => (values[k] ?? "").trim();
  const thoughts: HumanThought[] = [];
  const add = (t: HumanThought) => {
    if (!thoughts.some((x) => x.id === t.id)) thoughts.push(t);
  };

  const name = v("name_as_per_cnic") || v("title_of_account");
  const fatherOrHusband = v("father_husband_name");
  const motherName = v("mother_name");
  const occ = v("occupation") || v("profession");
  const sourceInc = v("source_of_income") || v("source_of_funds");
  const fpName = v("funds_provider_name");
  const fpCnic = v("funds_provider_cnic");
  const fpCap = v("funds_provider_capacity");
  const fpMobile = v("funds_provider_mobile");
  const nokName = v("next_of_kin_name");
  const nokRel = v("next_of_kin_relation") || v("next_of_kin_relationship");
  const remName = v("remitter_name");
  const remCnic = v("remitter_cnic");
  const remCountry = v("remitter_country");
  const remContact = v("remitter_contact");
  const mobile = v("mobile_no");
  const addr = v("present_address");
  const city = v("present_city");

  const status = classifyApplicantStatus(values);
  const dob = parseFlexibleDate(v("date_of_birth"));
  const issueDt = parseFlexibleDate(v("cnic_issue_date"));
  const expiryDt = parseFlexibleDate(v("cnic_expiry_date"));

  // Determine recommended Account Packet Type with human judgment
  const hasRemitData = Boolean(remName || remCnic || remCountry);
  let suggestedPacketType: AccountPacketType = detectAccountPacketType(
    values,
    Boolean(opts?.isJointOrMinor)
  );
  if (status.isMinor) {
    suggestedPacketType = "joint-minor-eos";
  } else if (hasRemitData && !/\b(asaan|assan|asan)\b/i.test(v("account_type"))) {
    suggestedPacketType = "remittance";
  } else if (status.isDependent && !status.isIndependentEarner && !/\b(asaan|assan|asan)\b/i.test(v("account_type"))) {
    suggestedPacketType = "joint-minor-eos";
  }

  // 1) Family & Relationship Reasoning
  let inferredProviderRelation: string | undefined;
  if (fpName) {
    if (fatherOrHusband && namesMatch(fpName, fatherOrHusband)) {
      inferredProviderRelation = status.isHousewife
        ? "Husband / Father (matches Father/Husband Name)"
        : "Father / Husband (matches Father/Husband Name)";
    } else if (motherName && namesMatch(fpName, motherName)) {
      inferredProviderRelation = "Mother (matches Mother's Name)";
    } else if (nokName && namesMatch(fpName, nokName) && nokRel) {
      inferredProviderRelation = `${nokRel} (matches Next of Kin)`;
    }
    if (
      status.isDependent &&
      inferredProviderRelation &&
      !fpCap
    ) {
      add({
        id: "human-suggest-fp-capacity",
        severity: "info",
        topic: "family",
        title: "Funds Provider matches family record",
        detail: `"${fpName}" matches ${inferredProviderRelation}. Consider filling Funds Provider Capacity (e.g. Father / Husband / Mother).`,
        fieldKey: "funds_provider_capacity",
        suggestion: status.isHousewife ? "Husband" : fatherOrHusband && namesMatch(fpName, fatherOrHusband) ? "Father" : "Mother",
      });
    }
  }

  // 2) Age + CNIC Dates + Life-Stage Logic
  if (dob && issueDt) {
    const ageAtIssue =
      issueDt.getFullYear() -
      dob.getFullYear() -
      (issueDt < new Date(issueDt.getFullYear(), dob.getMonth(), dob.getDate()) ? 1 : 0);
    if (ageAtIssue < 17 && ageAtIssue >= 0) {
      add({
        id: "human-cnic-issued-young",
        severity: "warning",
        topic: "age-cnic",
        title: "ID issued before age 18",
        detail: `ID Issue Date falls at age ${ageAtIssue}. Confirm whether this is a Juvenile/B-Form/Smart Card or a DOB/Issue Date typo.`,
        fieldKey: "cnic_issue_date",
      });
    }
  }
  if (issueDt && expiryDt && status.ageYears !== null && status.ageYears < 65) {
    const validYears = (expiryDt.getTime() - issueDt.getTime()) / (1000 * 60 * 60 * 24 * 365.25);
    if (validYears > 15) {
      add({
        id: "human-cnic-validity-long",
        severity: "warning",
        topic: "age-cnic",
        title: "Unusually long CNIC validity",
        detail: `Validity spans ~${Math.round(validYears)} years (standard NADRA CNIC is 10 years for applicants under 65). Double-check Issue/Expiry dates.`,
        fieldKey: "cnic_expiry_date",
      });
    }
  }
  if (status.isMinor && /\b(salaried|govt|business|sole\s*prop|proprietor|manager|officer|engineer|doctor)\b/i.test(`${occ} ${sourceInc}`)) {
    add({
      id: "human-minor-earner-conflict",
      severity: "warning",
      topic: "income",
      title: "Minor listed with adult occupation",
      detail: `Applicant is ${status.ageYears} yrs old (Minor), yet occupation/income reads "${occ || sourceInc}". Confirm DOB or whether this belongs to the Guardian / Funds Provider.`,
      fieldKey: "occupation",
    });
  }

  // 3) Occupation vs Source of Income vs Account Type Coherence
  if (
    (status.isHousewife || status.isStudent || status.isUnemployed) &&
    /\b(salary|salaried|business\s*profit|govt|trade|commission)\b/i.test(sourceInc) &&
    !fpName
  ) {
    add({
      id: "human-dep-income-conflict",
      severity: "warning",
      topic: "income",
      title: "Dependent status vs independent income",
      detail: `Occupation reads "${occ || status.labels.join(", ")}", yet Source of Income says "${sourceInc}" without a Funds Provider listed. Usually funds come from Father, Husband, or Family.`,
      fieldKey: "source_of_income",
    });
  }

  const activePacket = opts?.packetType;
  if (activePacket === "remittance" && !remName && !remCnic && !remCountry) {
    add({
      id: "human-remit-missing",
      severity: "warning",
      topic: "account-type",
      title: "Remittance account missing Remitter info",
      detail: `Home Remittance packet is selected, but Remitter Name, CNIC, and Country are all blank.`,
      fieldKey: "remitter_name",
    });
  }
  if (activePacket && activePacket === "salaried" && /\b(sole\s*prop|proprietor|shop|trader|business)\b/i.test(occ)) {
    add({
      id: "human-salaried-vs-business",
      severity: "warning",
      topic: "account-type",
      title: "Business occupation on Salaried packet",
      detail: `Occupation reads "${occ}", which looks like Business / Self-Employed rather than Salaried / Govt Employee.`,
    });
  }
  if (activePacket && activePacket === "business" && /\b(house\s*wife|housewife|student|unemploy|salaried|govt\s*employee|pensioner)\b/i.test(occ)) {
    add({
      id: "human-business-vs-other",
      severity: "warning",
      topic: "account-type",
      title: "Non-business occupation on Business packet",
      detail: `Occupation reads "${occ}" while Business / Self-Employed packet is selected. Check if Asaan, Salaried, or Joint Minor fits better.`,
    });
  }

  // 4) Geography sanity: City should normally appear inside Present Address
  if (city && addr && addr.length >= 16) {
    const cityNorm = norm(city);
    const addrNorm = norm(addr);
    if (cityNorm.length >= 4 && !addrNorm.includes(cityNorm)) {
      add({
        id: "human-city-address-check",
        severity: "info",
        topic: "geography",
        title: "City does not appear in Present Address",
        detail: `Present City is "${city}", which wasn't seen inside "${addr.slice(0, 60)}". Quick check recommended for address consistency.`,
        fieldKey: "present_city",
      });
    }
  }

  // 5) Phone sanity: Overseas Remitter phone shouldn't accidentally duplicate applicant's local 03XX
  const mobDigits = digitsOnly(mobile).replace(/^92/, "0").replace(/^0092/, "0");
  const remDigits = digitsOnly(remContact).replace(/^92/, "0").replace(/^0092/, "0");
  if (
    mobDigits.length >= 10 &&
    remDigits === mobDigits &&
    activePacket === "remittance"
  ) {
    add({
      id: "human-remit-same-phone",
      severity: "warning",
      topic: "phone",
      title: "Remitter phone duplicates applicant mobile",
      detail: `Remitter Contact ("${remContact}") is identical to the customer's own Mobile No ("${mobile}"). Verify whether the sender has a separate overseas number.`,
      fieldKey: "remitter_contact",
    });
  }
  if (
    status.isMinor &&
    mobDigits.length >= 10 &&
    digitsOnly(fpMobile).replace(/^92/, "0") === mobDigits
  ) {
    add({
      id: "human-minor-shared-phone-ok",
      severity: "info",
      topic: "phone",
      title: "Shared mobile is normal for a Minor",
      detail: `Minor applicant shares parent/guardian mobile "${mobile}" — acceptable under bank policy.`,
    });
  }

  // Build concise plain-English banker's mental story
  const who = name || "Applicant";
  const traits: string[] = [];
  if (status.isMinor && status.ageYears !== null) traits.push(`${status.ageYears} yrs · Minor`);
  else if (status.isMajor && status.ageYears !== null) traits.push(`${status.ageYears} yrs · Major`);
  if (status.isHousewife) traits.push("Housewife");
  else if (status.isStudent) traits.push("Student");
  else if (status.isUnemployed) traits.push("Unemployed");
  else if (occ) traits.push(occ);

  const traitText = traits.length > 0 ? ` (${traits.join(", ")})` : "";
  const recLabel = ACCOUNT_PACKET_LABELS[suggestedPacketType];
  let story = `Human-AI reads: ${who}${traitText} — best fit is ${recLabel}.`;
  if (status.needsFundsProvider) {
    if (fpName) {
      story += ` Receiving funds from: ${fpName}${inferredProviderRelation ? ` [${inferredProviderRelation}]` : ""} (dependent/unemployed applicant).`;
    } else {
      story += ` Dependent/unemployed — funds must come from an employed person or business (Funds Provider).`;
    }
  } else if (status.isIndependentEarner) {
    story += ` Self-funded (${occ || sourceInc || "employed/business"}) — funds source for self/family is Customer.`;
  } else if (hasRemitData && remName) {
    story += ` Remitter: ${remName}${remCountry ? ` (${remCountry})` : ""}.`;
  }

  return {
    narrative: story,
    suggestedPacketType,
    status,
    inferredProviderRelation,
    thoughts,
  };
}
