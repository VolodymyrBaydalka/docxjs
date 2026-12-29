import { Length } from "./document/common";
import { ParagraphTab } from "./document/paragraph";

interface TabStop {
	pos: number;
	leader: string;
	style: string;
}

const defaultTab: TabStop = { pos: 0, leader: "none", style: "left" };
const defaultTabStop = 36; // used when w:defaultTabStop is omitted
const tolerance = 0.5; // a tab that is already at a stop goes to the next one

export function computePixelToPoint(container: HTMLElement = document.body) {
	const temp = document.createElement("div");
	temp.style.width = '100pt';
	
	container.appendChild(temp);
	const result = 100 / temp.offsetWidth;
	container.removeChild(temp);

	return result
}

interface TabParagraph {
	elem: HTMLElement;
	spans: HTMLElement[];
	stops: TabStop[];
	indent: number;
	right: number;
}

/**
 * Tabs of one paragraph depend on each other: a tab moves everything after it.
 * So the first tab of every paragraph is measured and applied, then the second, and so on.
 * Within a round all reads come before all writes, to avoid a layout per tab.
 */
export function updateTabStops(tabs: { span: HTMLElement, stops: ParagraphTab[] }[], defaultTabSize: Length, pixelToPoint: number = 72 / 96) {
	const defaultSize = lengthToPoint(defaultTabSize) || defaultTabStop;
	const paragraphs = new Map<HTMLElement, TabParagraph>();

	for (const { span, stops } of tabs) {
		const elem = span.closest("p");

		if (!elem)
			continue;

		if (!paragraphs.has(elem))
			paragraphs.set(elem, measureParagraph(elem, stops, pixelToPoint));

		paragraphs.get(elem).spans.push(span);
	}

	for (const { spans } of paragraphs.values()) {
		for (const span of spans)
			span.innerHTML = "&nbsp;";
	}

	let round = Array.from(paragraphs.values());

	for (let i = 0; round.length > 0; i++) {
		const measured = round.map(p => measureTab(p, i, defaultSize, pixelToPoint));

		round.forEach((p, j) => measured[j] && applyTab(p.spans[i], measured[j]));
		round = round.filter(p => p.spans.length > i + 1);
	}
}

// All positions are in points from the text margin, which is what w:pos is relative to.
// The right edge is taken before any tab is applied, as tabs can stretch a table cell.
function measureParagraph(elem: HTMLElement, tabs: ParagraphTab[], pixelToPoint: number): TabParagraph {
	const indent = parseFloat(getComputedStyle(elem).marginLeft) * pixelToPoint;
	const right = indent + elem.getBoundingClientRect().width * pixelToPoint;
	const stops: TabStop[] = (tabs ?? []).filter(t => t.style != "clear").map(t => ({
		pos: lengthToPoint(t.position),
		leader: t.leader,
		style: t.style
	}));

	// the left indent is a tab stop for the text hanging before it
	if (indent > 0)
		stops.push({ ...defaultTab, pos: indent });

	return { elem, spans: [], stops: stops.sort((a, b) => a.pos - b.pos), indent, right };
}

function measureTab({ elem, spans, stops, indent, right }: TabParagraph, index: number, defaultSize: number, pixelToPoint: number) {
	const span = spans[index];
	const bb = span.getBoundingClientRect();
	const left = (bb.left - elem.getBoundingClientRect().left) * pixelToPoint + indent;
	let stop = stops.find(t => t.pos > left + tolerance);

	if (!stop) {
		const pos = (Math.floor((left + tolerance) / defaultSize) + 1) * defaultSize;

		if (pos >= right)
			return null;

		stop = { ...defaultTab, pos };
	}

	// a stop outside of the paragraph would stretch the table cell or wrap the line
	let width = Math.min(stop.pos, right) - left;

	if (stop.style == "right" || stop.style == "center") {
		const range = document.createRange();
		range.setStartAfter(span);

		if (index + 1 < spans.length) {
			range.setEndBefore(spans[index + 1]);
		} else {
			range.setEnd(elem, elem.childNodes.length);
		}

		const mul = stop.style == "center" ? 0.5 : 1;
		width -= mul * range.getBoundingClientRect().width * pixelToPoint;
	}

	// word-spacing is added to the width of the space itself
	return { spacing: Math.max(width, 0) - bb.width * pixelToPoint, leader: stop.leader };
}

function applyTab(elem: HTMLElement, { spacing, leader }: { spacing: number, leader: string }) {
	elem.style.textDecoration = "inherit";
	elem.style.wordSpacing = `${spacing.toFixed(2)}pt`;

	switch (leader) {
		case "dot":
		case "middleDot":
			elem.style.textDecoration = "underline";
			elem.style.textDecorationStyle = "dotted";
			break;

		case "hyphen":
		case "heavy":
		case "underscore":
			elem.style.textDecoration = "underline";
			break;
	}
}

function lengthToPoint(length: Length): number {
	return parseFloat(length);
}