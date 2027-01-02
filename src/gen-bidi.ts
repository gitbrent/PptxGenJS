/**
 * PptxGenJS: Right-to-Left Text
 *
 * PowerPoint picks the direction of digits and punctuation from the language of the text run they are in.
 * `rtl="1"` on the paragraph is not enough: a single run holding both Hebrew/Arabic and English shows `C++` as `++C`,
 * `$1,200` as `1,200$`, and puts the full stop on the wrong side. Runs therefore need to be split by direction.
 */

const RTL = '\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC' // Hebrew, Arabic, Syriac, Thaana, N'Ko and their presentation forms
const LTR = 'A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u052F\u1E00-\u1FFF' // Latin, Greek, Cyrillic

const HAS_RTL = new RegExp(`[${RTL}]`)
const HAS_LTR = new RegExp(`[${LTR}]`)
const IS_WORD = new RegExp(`[${RTL}${LTR}\\d_]`)
const ARABIC_SCRIPT = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFC]/
const RTL_LANG = /^(ar|arc|azb|ckb|dv|fa|he|iw|ks|ku|nqo|pnb|ps|sd|syr|ug|ur|yi)\b/i

// From the first Latin letter (with digits glued to it: 16GB) to the last one before RTL text, plus a symbol tail: C++, C#, path/
const LTR_PHRASE = new RegExp(`(?:\\d[\\d.,:\\-]*)?[${LTR}](?:[^${RTL}\\r\\n]*[${LTR}\\d])?[+#*%/>_]*`, 'g')
// "Docker. 15 <rtl text>": the number starts a new sentence or clause
const CLAUSE_THEN_NUMBER = /[.,;:!?]\s+(?=\d)|\s[-\u2013\u2014]\s(?=\d)/g
// Numbers that fall apart in RTL text: +972 50 123 4567, 050 123 4567, 3 + 4 = 7, -5, $1,200
const LTR_NUMBER =
	/(?:\+\d[\d\- ]{6,}\d|0\d{1,2} \d[\d\- ]{4,}\d|\d+(?:\.\d+)?(?: ?[+\u00D7*/=<>] ?-?\d+(?:\.\d+)?){2,}|[-+\u2212]\d(?:[\d.,]*\d)?%?)|([-+\u2212]?[$\u20AC\u00A3\u00A5]\d(?:[\d.,]*\d)?)/g

/** Extend a phrase to the left over symbols that belong to it: `.NET`, `@user`, `-v`, `--save` */
function phraseStart (text: string, start: number, min: number): number {
	let pos = start
	while (pos > min && /[.@#/~$\\<]/.test(text[pos - 1])) pos--
	while (pos < start && pos > 0 && IS_WORD.test(text[pos - 1])) pos++
	if (pos < start) return pos

	while (pos > min && start - pos < 2 && text[pos - 1] === '-') pos--
	return pos < start && (pos === 0 || !(IS_WORD.test(text[pos - 1]) || text[pos - 1] === '-')) ? pos : start
}

/**
 * Mark which characters of a right-to-left paragraph have to read left-to-right
 * @param {string} text - text of the whole paragraph
 * @returns {boolean[]} one flag per character: `true` = left-to-right
 */
export function getLtrMask (text: string): boolean[] {
	if (!HAS_RTL.test(text) && HAS_LTR.test(text)) return new Array(text.length).fill(true)

	const mask: boolean[] = new Array(text.length).fill(false)
	const mark = (from: number, to: number): void => { if (from < to) mask.fill(true, from, to) }
	let match: RegExpExecArray

	// A: Words and phrases
	let prevEnd = 0
	LTR_PHRASE.lastIndex = 0
	while ((match = LTR_PHRASE.exec(text))) {
		let end = match.index + match[0].length
		let start = phraseStart(text, match.index, prevEnd)
		prevEnd = end

		for (const cut of Array.from(match[0].matchAll(CLAUSE_THEN_NUMBER))) {
			const cutAt = match.index + cut.index
			if (!HAS_LTR.test(text.slice(cutAt + cut[0].length, end))) {
				end = cutAt
				break
			}
		}

		// Brackets that open or close outside of the phrase belong to the RTL text
		const open: number[] = []
		for (let idx = start; idx < end; idx++) {
			if ('([{'.includes(text[idx])) open.push(idx)
			else if (')]}'.includes(text[idx]) && open.pop() === undefined) {
				mark(start, idx)
				start = idx + 1
				while (start < end && text[start] === ' ') start++
			}
		}
		while (open.length > 0 && end < text.length && ')]}'.includes(text[end])) {
			open.pop()
			end++
		}
		if (open.length > 0) {
			mark(start, open[0])
			start = open[0] + 1
		}
		mark(start, end)
	}

	// B: Numbers
	LTR_NUMBER.lastIndex = 0
	while ((match = LTR_NUMBER.exec(text))) {
		const before = match.index > 0 ? text[match.index - 1] : ''
		const isCurrency = match[1] !== undefined
		const isSigned = /^[-+\u2212]/.test(match[0])
		// A sign right after a letter is a hyphen, not a minus
		const isGlued = before !== '' && (IS_WORD.test(before) || (!isCurrency && before === '-'))
		if (isGlued && (!isCurrency || isSigned)) {
			LTR_NUMBER.lastIndex = match.index + 1
			continue
		}
		if (!mask.slice(match.index, match.index + match[0].length).includes(true)) mark(match.index, match.index + match[0].length)
	}

	return mask
}

/**
 * Get the language for each direction, respecting the `lang` option where it fits
 * @param {string} text - text of the whole paragraph
 * @param {string} lang - `lang` option
 */
export function getBidiLangs (text: string, lang?: string): { rtl: string, ltr: string } {
	const isRtlLang = RTL_LANG.test(lang || '')
	return {
		rtl: isRtlLang ? lang : ARABIC_SCRIPT.test(text) ? 'ar-SA' : 'he-IL',
		ltr: lang && !isRtlLang ? lang : 'en-US',
	}
}
