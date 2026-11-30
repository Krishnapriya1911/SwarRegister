import type { Person, Visit } from "./store.ts";

const numberWords: Record<string, number> = {
  zero: 0,
  one: 1,
  two: 2,
  three: 3,
  four: 4,
  five: 5,
  six: 6,
  seven: 7,
  eight: 8,
  nine: 9,
  ten: 10,
  eleven: 11,
  twelve: 12,
  thirteen: 13,
  fourteen: 14,
  fifteen: 15,
  sixteen: 16,
  seventeen: 17,
  eighteen: 18,
  nineteen: 19,
  twenty: 20,
  thirty: 30,
  forty: 40,
  fifty: 50,
  sixty: 60,
  seventy: 70,
  eighty: 80,
  ninety: 90,
  hundred: 100,
};
const monthNumbers: Record<string, number> = {
  january: 0,
  february: 1,
  march: 2,
  april: 3,
  may: 4,
  june: 5,
  july: 6,
  august: 7,
  september: 8,
  october: 9,
  november: 10,
  december: 11,
};

function escapeRegExp(value: string) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function numberValue(value: string): number | undefined {
  const numeric = Number(value);
  if (Number.isFinite(numeric) && /^\d+$/.test(value)) return numeric;
  let total = 0;
  let current = 0;
  const tokens = value.toLowerCase().replaceAll("-", " ").split(/\s+/);
  for (const token of tokens) {
    if (token === "and") continue;
    const val = numberWords[token];
    if (val === undefined) return undefined;
    if (val === 100) current = Math.max(1, current) * 100;
    else current += val;
  }
  total += current;
  return total > 0 ? total : undefined;
}

function splitNarration(text: string, people: Person[]) {
  const names = people
    .flatMap((person) => [person.name, person.name.split(/\s+/)[0]])
    .sort((a, b) => b.length - a.length)
    .map(escapeRegExp);
  const personPattern = names.join("|");
  const normalize = text
    .replace(/[.!?;](?=\s|$)/g, "\n")
    .replace(/\n+/g, "\n");
  const separated = personPattern
    ? normalize
        .replace(
          new RegExp(`,\\s*(?=(?:${personPattern})(?:\\b|'s\\b))`, "gi"),
          "\n",
        )
        .replace(
          new RegExp(
            `\\b(?:and|then|also)\\s+(?:for\\s+)?(?=(?:${personPattern})(?:\\b|'s\\b))`,
            "gi",
          ),
          "\n",
        )
    : normalize;
  return separated
    .split(/\n+/)
    .map((part) => part.replace(/^[\s,]+|[\s,.!?;]+$/g, "").trim())
    .filter(Boolean);
}

function findPerson(chunk: string, people: Person[]) {
  return people
    .slice()
    .sort((a, b) => b.name.length - a.name.length)
    .find((person) => {
      const first = person.name.split(/\s+/)[0];
      return new RegExp(`\\b${escapeRegExp(first)}(?:'s)?\\b`, "i").test(
        chunk,
      );
    });
}

function parseFollowup(chunk: string, now: Date): string {
  const relative = chunk.match(/\b(?:in|after)\s+(\d+)\s+(day|week)s?\b/i);
  if (relative) {
    const result = new Date(now);
    result.setDate(result.getDate() + Number(relative[1]) * (relative[2].toLowerCase() === "week" ? 7 : 1));
    return result.toISOString().slice(0, 10);
  }

  const months = Object.keys(monthNumbers).join("|");
  const numberWordPattern = Object.keys(numberWords)
    .filter((word) => numberWords[word] <= 31)
    .join("|");
  const datePattern = new RegExp(
    `\\b(${months})\\s+(\\d{1,2}(?:st|nd|rd|th)?|${numberWordPattern})(?:,?\\s+(20\\d{2}))?\\b`,
    "i",
  );
  const match = chunk.match(datePattern);
  if (!match) return "";
  const month = monthNumbers[match[1].toLowerCase()];
  const day = numberValue(match[2].replace(/(st|nd|rd|th)$/i, ""));
  if (!day || day < 1 || day > 31) return "";
  let year = match[3] ? Number(match[3]) : now.getFullYear();
  const candidate = new Date(year, month, day);
  if (candidate.getMonth() !== month || candidate.getDate() !== day) return "";
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  if (!match[3] && candidate < today) {
    year += 1;
    candidate.setFullYear(year);
  }
  return `${candidate.getFullYear()}-${String(candidate.getMonth() + 1).padStart(2, "0")}-${String(candidate.getDate()).padStart(2, "0")}`;
}

function extractIntervention(chunk: string) {
  const unit = "(?:iron\\s+tablets?|tablets?|supplements?|vaccines?|doses?)";
  const quantity = `(?:\\d{1,3}|(?:${Object.keys(numberWords)
    .filter((word) => word !== "hundred")
    .join("|")})(?:[-\\s]+(?:(?:and)[-\\s]+)?(?:${Object.keys(numberWords)
    .filter((word) => word !== "hundred")
    .join("|")}|hundred))*)`;
  const pattern = new RegExp(`\\b(${quantity})\\s+(${unit})\\b`, "gi");
  const matches = [...chunk.matchAll(pattern)];
  if (!matches.length) return { intervention: "", quantity: "", corrected: false };
  const last = matches[matches.length - 1];
  const value = numberValue(last[1]);
  return {
    intervention: last[2].replace(/\b\w/g, (char) => char.toUpperCase()),
    quantity: value === undefined ? "" : String(value),
    corrected: matches.length > 1,
  };
}

export function parseNarration(
  narration: string,
  people: Person[],
  now = new Date(),
): Visit[] {
  return splitNarration(narration, people).map((chunk, index) => {
    const person = findPerson(chunk, people);
    const category =
      person?.category ||
      (/vaccin|immun|child/i.test(chunk)
        ? "Child health"
        : /nutrition|diet|food/i.test(chunk)
          ? "Nutrition"
          : /pregnan|iron|maternal/i.test(chunk)
            ? "Maternal health"
            : "Household visit");
    const intervention = extractIntervention(chunk);
    const followup = parseFollowup(chunk, now);
    const followupMentioned = /follow.?up|next check.?up|next week|after|in\s+\d+\s+(?:day|week)s?/i.test(chunk);
    const notes = [
      person ? "Matched to the demo directory." : "Beneficiary not matched; select or add a person before saving.",
      intervention.corrected ? "Multiple quantities were spoken; review the final value." : "",
      followupMentioned && !followup ? "Follow-up mentioned without a clear date; confirm it before saving." : "",
    ].filter(Boolean).join(" ");

    return {
      id: `D-${now.getTime()}-${index}`,
      person: person?.name || "",
      household: person?.household || "",
      category,
      date: now.toISOString().slice(0, 10),
      observation: chunk,
      intervention: intervention.intervention || (/visit completed/i.test(chunk) ? "Visit completed" : ""),
      quantity: intervention.quantity,
      followup,
      notes,
    } satisfies Visit;
  });
}
