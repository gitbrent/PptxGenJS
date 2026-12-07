/**
 * Regression test for https://github.com/gitbrent/PptxGenJS/issues/1449 (Defects 1 + 2):
 * `addShape("oval")` / `addShape("roundedRectangle")` / `addShape("star")` used to
 * write the invalid preset strings verbatim into `<a:prstGeom prst="...">`,
 * which PowerPoint rejects ("unreadable content was removed"). They must now
 * map to the valid OOXML presets `ellipse` / `roundRect` / `star5`, while the
 * enum path (`pres.shapes.OVAL`, ...) and already-correct literal strings
 * stay unchanged.
 *
 * No test framework: plain Node assertions, exit code 0 = pass, 1 = fail.
 * Run after building the library: `npm run build && npm test`
 * (the test loads the fresh build output in `src/bld/`).
 */
import PptxGenJS from '../src/bld/pptxgen.cjs.js'
import { execFileSync } from 'node:child_process'
import { unlinkSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

let failures = 0
function check(label, actual, expected) {
	if (actual === expected) {
		console.log(`PASS: ${label} -> "${actual}"`)
	} else {
		failures++
		console.error(`FAIL: ${label} -> expected "${expected}", got "${actual}"`)
	}
}

const pptx = new PptxGenJS()
const slide = pptx.addSlide()

// Defect 1 + 2: human-readable alias strings must map to valid OOXML presets
slide.addShape('oval', { x: 1, y: 1, w: 0.4, h: 0.4 })
slide.addShape('roundedRectangle', { x: 1, y: 2, w: 2, h: 1, rectRadius: 0.1 })
slide.addShape('star', { x: 1, y: 3.5, w: 1, h: 1 })

// Enum path (already correct) must stay unchanged
slide.addShape(pptx.shapes.OVAL, { x: 4, y: 1, w: 0.4, h: 0.4 })
slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, { x: 4, y: 2, w: 2, h: 1 })

// Already-correct literal preset strings must pass through unchanged
slide.addShape('ellipse', { x: 4, y: 3.5, w: 0.4, h: 0.4 })
slide.addShape('roundRect', { x: 4, y: 4.5, w: 2, h: 1 })
slide.addShape('star5', { x: 4, y: 5.5, w: 1, h: 1 })

// Unrelated presets must be untouched
slide.addShape('rect', { x: 7, y: 1, w: 1, h: 1 })
slide.addShape('triangle', { x: 7, y: 2, w: 1, h: 1 })

// Same alias mapping applies to the shape option of addText()
slide.addText('alias text shape', { x: 7, y: 3.5, w: 2, h: 1, shape: 'oval' })

const outFile = join(tmpdir(), 'pptxgenjs-1449-test.pptx')
await pptx.writeFile({ fileName: outFile })
const slideXml = execFileSync('unzip', ['-p', outFile, 'ppt/slides/slide1.xml'], { encoding: 'utf8' })
const prsts = [...slideXml.matchAll(/prstGeom prst="([^"]+)"/g)].map(m => m[1])
unlinkSync(outFile)

console.log('prst values in slide1.xml:', JSON.stringify(prsts))

// 11 shapes above, in insertion order
const expected = ['ellipse', 'roundRect', 'star5', 'ellipse', 'roundRect', 'ellipse', 'roundRect', 'star5', 'rect', 'triangle', 'ellipse']
check('shape count', prsts.length, expected.length)
expected.forEach((exp, i) => check(`shape #${i + 1}`, prsts[i], exp))
check('no invalid "oval" prst', prsts.includes('oval'), false)
check('no invalid "roundedRectangle" prst', prsts.includes('roundedRectangle'), false)
check('no invalid "star" prst', prsts.includes('star'), false)

if (failures > 0) {
	console.error(`\n${failures} check(s) failed`)
	process.exit(1)
}
console.log('\nAll shape-preset alias checks passed')
