// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Collects parse warnings raised deep inside pure attribute parsers (invalid enumeration values)
// without threading a context through every call. The sink is scoped to synchronous sections so
// concurrent asynchronous loads never mix warnings.
let sink: string[] | undefined;

/** Runs `fn` with `warnings` as the active sink; nesting restores the previous sink. */
export function withParseWarnings<T>(warnings: string[] | undefined, fn: () => T): T {
	const previous = sink;
	sink = warnings;
	try {
		return fn();
	} finally {
		sink = previous;
	}
}

// The warnings already in each list, so adding one is a set lookup rather than a scan of the whole list
// (a file with tens of thousands of distinct invalid values took tens of seconds to load). Lists are
// append-only; entries pushed directly are picked up on the next add.
const seenWarnings = new WeakMap<string[], { set: Set<string>; length: number }>();

/** Appends `message` to `list` unless it is already there, in time independent of the list's length. */
export function addUniqueWarning(list: string[], message: string): void {
	let seen = seenWarnings.get(list);
	if (!seen || seen.length > list.length) {
		seen = { set: new Set(), length: 0 };
		seenWarnings.set(list, seen);
	}
	for (; seen.length < list.length; seen.length++) seen.set.add(list[seen.length]!);
	if (seen.set.has(message)) return;
	list.push(message);
	seen.set.add(message);
	seen.length++;
}

/** Records a de-duplicated warning when a sink is active. */
export function reportParseWarning(message: string): void {
	if (sink) addUniqueWarning(sink, message);
}

/**
 * Validates a raw attribute against an XSD enumeration guard. Missing values return undefined
 * silently; invalid ones are dropped with a warning naming the attribute.
 */
export function enumValue<T extends string>(
	guard: (value: unknown) => value is T,
	raw: string | null | undefined,
	label: string,
): T | undefined {
	if (raw === null || raw === undefined || raw === '') return undefined;
	if (guard(raw)) return raw;
	reportParseWarning(`Ignored invalid ${label} value “${raw}”; it is not allowed by the schema.`);
	return undefined;
}
