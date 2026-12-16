import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildExtensions } from '../src/renderer/editor/extensions'

// jsdom has no ClipboardEvent; the view still runs its real clipboard parser.
beforeAll(() => vi.stubGlobal('ClipboardEvent', Event))
afterAll(() => vi.unstubAllGlobals())

let editor: Editor
function createEditor(content = '') {
  editor = new Editor({
    extensions: buildExtensions({
      slashController: {
        onOpen() {},
        onUpdate() {},
        onKeyDown: () => false,
        onClose() {},
      },
      slashItems: () => [],
    }),
    content,
  })
  return editor
}
afterEach(() => editor?.destroy())

function pasteText(text: string) {
  const event = new Event('paste', { bubbles: true, cancelable: true })
  Object.defineProperty(event, 'clipboardData', {
    value: {
      getData: (type: string) => (type === 'text/plain' ? text : ''),
      files: [],
      items: [],
      types: ['text/plain'],
    },
  })
  editor.view.dom.dispatchEvent(event)
}

function formulas() {
  const found: { type: string; latex: string }[] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'inlineMath' || node.type.name === 'blockMath')
      found.push({ type: node.type.name, latex: node.attrs.latex })
  })
  return found
}

describe('formula clipboard integration', () => {
  it.each([
    ['$E=mc^2$', 'inlineMath', 'E=mc^2'],
    [String.raw`\(E=mc^2\)`, 'inlineMath', 'E=mc^2'],
    ['$$\nx^2 + y^2\n$$', 'blockMath', 'x^2 + y^2'],
    [String.raw`\[x^2 + y^2\]`, 'blockMath', 'x^2 + y^2'],
  ])('pastes %s as a formula and preserves it on reopen', (text, type, latex) => {
    createEditor()
    pasteText(text)
    expect(formulas()).toEqual([{ type, latex }])
    const saved = editor.getMarkdown()
    editor.commands.setContent(saved, { contentType: 'markdown' })
    expect(formulas()).toEqual([{ type, latex }])
    expect(() => editor.state.doc.check()).not.toThrow()
  })

  it('preserves surrounding HTML marks while converting a formula', () => {
    createEditor().view.pasteHTML(
      String.raw`<p><strong>Energy</strong> \(E=mc^2\) <a href="https://example.com">source</a></p>`,
    )
    expect(formulas()).toEqual([{ type: 'inlineMath', latex: 'E=mc^2' }])
    expect(editor.getHTML()).toContain('<strong>Energy</strong>')
    expect(editor.getHTML()).toContain('href="https://example.com"')
    expect(editor.state.doc.textContent).toBe('Energy  source')
  })

  it('recovers rendered KaTeX from its TeX annotation without duplicate visual text', () => {
    createEditor().view.pasteHTML(
      '<p>Energy <span class="katex"><span class="katex-mathml"><math><semantics><mrow><mi>E</mi></mrow><annotation encoding="application/x-tex">E=mc^2</annotation></semantics></math></span><span class="katex-html">duplicate visual text</span></span>.</p>',
    )
    expect(formulas()).toEqual([{ type: 'inlineMath', latex: 'E=mc^2' }])
    expect(editor.state.doc.textContent).toBe('Energy .')
  })

  it.each([
    'paid $5 and $10',
    String.raw`see \[1\] and \(note\)`,
    '`$x^2$`',
    '```latex\n\\(x^2\\)\n```',
  ])('does not turn literal source into formulas: %s', (text) => {
    createEditor()
    pasteText(text)
    expect(formulas()).toEqual([])
    expect(editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n')).toContain(
      text.startsWith('`$') ? '$x^2$' : text,
    )
  })

  it('preserves source pasted into a code block', () => {
    createEditor('<pre><code></code></pre>')
    pasteText(String.raw`\(x^2\) $y_1$`)
    expect(formulas()).toEqual([])
    expect(editor.state.doc.textContent).toBe(String.raw`\(x^2\) $y_1$`)
  })

  it('preserves formulas inside HTML code', () => {
    createEditor().view.pasteHTML('<p><code>$x^2$</code></p><pre><code>\\(y^2\\)</code></pre>')
    expect(formulas()).toEqual([])
    expect(editor.state.doc.textContent).toBe(String.raw`$x^2$\(y^2\)`)
  })
  it('keeps code source unchanged beside a rendered formula', () => {
    createEditor()
    pasteText('\\(E=mc^2\\)\n\n`\\(x^2\\)`\n\n```latex\n\\[y^2\\]\n```')
    expect(formulas()).toEqual([{ type: 'inlineMath', latex: 'E=mc^2' }])
    const code: string[] = []
    editor.state.doc.descendants((node) => {
      if (node.type.spec.code || node.marks.some((mark) => mark.type.spec.code))
        code.push(node.textContent)
    })
    expect(code).toContain(String.raw`\(x^2\)`)
    expect(editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n')).toContain(
      '```latex\n\\[y^2\\]\n```',
    )
  })

  it('preserves display math from rich HTML', () => {
    createEditor().view.pasteHTML(
      '<div class="katex-display"><span class="katex"><math><semantics><annotation encoding="application/x-tex">x^2 + y^2</annotation></semantics></math><span>duplicate</span></span></div>',
    )
    expect(formulas()).toEqual([{ type: 'blockMath', latex: 'x^2 + y^2' }])
    expect(editor.state.doc.textContent).toBe('')
  })

  it('keeps text and formulas on both sides of a multiline display block', () => {
    createEditor()
    pasteText('Before $a_1$\n\n\\[\nx^2 + y^2\n\\]\n\nAfter $b_2$')
    expect(formulas()).toEqual([
      { type: 'inlineMath', latex: 'a_1' },
      { type: 'blockMath', latex: 'x^2 + y^2' },
      { type: 'inlineMath', latex: 'b_2' },
    ])
    expect(editor.state.doc.textContent).toBe('Before After ')
    editor.commands.undo()
    expect(formulas()).toEqual([])
    expect(editor.state.doc.textContent).toBe('')
  })

  it.each(['inline', 'display'])('removes Wikipedia %s fallback images', (display) => {
    createEditor().view.pasteHTML(
      `<span class="mwe-math-element"><math display="${display === 'display' ? 'block' : 'inline'}"><semantics><annotation encoding="application/x-tex">E=mc^2</annotation></semantics></math><img class="mwe-math-fallback-image-${display}" src="https://example.com/math.svg"></span>`,
    )
    expect(formulas()).toEqual([
      { type: display === 'display' ? 'blockMath' : 'inlineMath', latex: 'E=mc^2' },
    ])
    expect(editor.getHTML()).not.toContain('<img')
  })

  it('keeps surrounding plain text on the default parser path', () => {
    createEditor()
    pasteText('# Title $x^2$\n> quote\n[link](https://example.com)\n---')
    expect(formulas()).toEqual([{ type: 'inlineMath', latex: 'x^2' }])
    expect(editor.state.doc.firstChild?.type.name).toBe('paragraph')
    expect(editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n')).toBe(
      '# Title \n> quote\n[link](https://example.com)\n---',
    )
  })

  it('does not insert empty paragraphs around display math', () => {
    createEditor()
    pasteText('Before\n$$x^2$$\nAfter')
    expect(editor.getJSON().content?.map((node) => [node.type, node.content?.[0]?.text])).toEqual([
      ['paragraph', 'Before'],
      ['blockMath', undefined],
      ['paragraph', 'After'],
    ])
  })

  it('preserves active marks on ordinary plain-text paste', () => {
    createEditor('<p><strong>before after</strong></p>')
    editor.commands.setTextSelection(8)
    pasteText('ordinary text ')
    expect(editor.getHTML()).toContain('<strong>before ordinary text after</strong>')
  })

  it('does not convert escaped dollar delimiters in rich text', () => {
    createEditor().view.pasteHTML(String.raw`<p>\$x^2\$ and $y_1$</p>`)
    expect(formulas()).toEqual([{ type: 'inlineMath', latex: 'y_1' }])
    expect(editor.state.doc.textContent).toBe(String.raw`\$x^2\$ and `)
  })
  it.each([String.raw`<p>\[<br>x^2 + y^2<br>\]</p>`, '<p>$$<br><span>x^2 + y^2</span><br>$$</p>'])(
    'pastes multiline rich display math: %s',
    (html) => {
      createEditor().view.pasteHTML(html)
      expect(formulas()).toEqual([{ type: 'blockMath', latex: 'x^2 + y^2' }])
      expect(editor.state.doc.textContent).toBe('')
    },
  )
})

describe('Mermaid clipboard', () => {
  const svg =
    '<svg id="chatgpt-mermaid-_r_918_"><style>#chatgpt-mermaid-x{font-family:test}</style>' +
    '<g class="node" id="flowchart-A_1-0"><text>起点</text></g><g class="node" data-id="B"><text>终点</text></g>' +
    '<g class="edgePaths"><path id="L_A_1_B_0" marker-end="url(#arrow)"/></g>' +
    '<g class="edgeLabel"><g data-id="L_A_1_B_0"><text>结果</text></g></g></svg>'
  it('restores two SVG graphs, their labels and surrounding marks through Markdown', async () => {
    createEditor().view.pasteHTML(
      '<p><strong>Before</strong></p>' + svg + '<p>Middle</p>' + svg + '<p>After</p>',
    )
    const saved = editor.getMarkdown()
    expect(saved).not.toContain('font-family')
    expect(saved).toContain('**Before**')
    expect(saved).toContain('Middle')
    expect(saved).toContain('After')
    expect(saved.match(/n0 -->\|"结果"\| n1/g)).toHaveLength(2)
    editor.commands.setContent(saved, { contentType: 'markdown' })
    const blocks = editor.getJSON().content!.filter((n) => n.attrs?.language === 'mermaid')
    expect(blocks).toHaveLength(2)
    const { default: mermaid } = await import('mermaid')
    await mermaid.parse(blocks[0].content![0].text!)
  })
  it('prefers embedded source and never guesses unknown edges', () => {
    createEditor().view.pasteHTML(
      '<div data-mermaid-source="graph LR;X-->Y">' +
        svg +
        '</div>' +
        svg.replace('L_A_1_B_0', 'unknown'),
    )
    expect(editor.getMarkdown()).toContain('graph LR;X-->Y')
    expect(editor.getMarkdown()).toContain('起点 · 终点 · 结果')
    expect(editor.getMarkdown()).not.toContain('n0')
  })
  it('recognizes a bare flowchart copied from a diagram', () => {
    createEditor()
    pasteText('flowchart LR\nA --> B')
    expect(editor.getJSON().content![0].attrs?.language).toBe('mermaid')
  })
  it('keeps fenced source editable', () => {
    createEditor()
    pasteText('Intro\n```mermaid\nflowchart LR\nA --> B\n```\nEnd')
    expect(editor.getJSON().content!.some((n) => n.attrs?.language === 'mermaid')).toBe(true)
    expect(editor.getMarkdown()).toContain('End')
  })
  it('removes only flattened ChatGPT styles outside code', () => {
    createEditor()
    const css = String.raw`#chatgpt-mermaid-\_r\_918\_{font-family:test;}#chatgpt-mermaid-x :root{--mermaid-font-family:test;}`
    pasteText(css + 'UI云端\n\n```css\n' + css + '\n```')
    expect(editor.state.doc.textContent).toContain('UI云端')
    expect(editor.state.doc.textContent.split('font-family:test')).toHaveLength(3)
  })
})
