// F-014 Q-12: comma-separated Entra object ids in EXTRACT_ALLOWED_OIDS. Unset or empty means nobody (fail closed).
export const parseOids = (raw: string | undefined): Set<string> => new Set((raw ?? "").split(",").map((o) => o.trim().toLowerCase()).filter(Boolean));
export const oidAllowed = (raw: string | undefined, oid: string): boolean => parseOids(raw).has(oid.trim().toLowerCase()) && oid.trim() !== "";
