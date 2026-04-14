/**
 * Modulium — DOCX Engine
 *
 * Parses .docx files (which are ZIP archives of XML), extracts the heading
 * structure into a tree, scans for placeholder variables, and generates
 * new .docx files containing only selected sections.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PLACEHOLDER_RE = /<<([^$>][^>]*)>>/g;
const FORMULA_RE = /<<\$(\w+)\s*=\s*([^>]+)>>/g;

class DocxEngine {
    constructor() {
        this.zip = null;
        this.rawDocXml = null;
        this.documentXml = null;
        this.bodyElements = [];
        this.sections = [];
        this.preambleIndices = [];
        this.placeholders = [];
        this.formulas = [];
        this.fileName = '';
    }

    /**
     * Load and parse a .docx file
     * @param {File} file - The .docx file from an input or drop
     * @returns {Object} { sections, placeholders, formulas }
     */
    async load(file) {
        this.fileName = file.name;
        const arrayBuffer = await file.arrayBuffer();
        this.zip = await JSZip.loadAsync(arrayBuffer);

        const docXmlFile = this.zip.file('word/document.xml');
        if (!docXmlFile) {
            throw new Error('Invalid .docx file: missing word/document.xml');
        }

        this.rawDocXml = await docXmlFile.async('string');
        const parser = new DOMParser();
        this.documentXml = parser.parseFromString(this.rawDocXml, 'application/xml');

        const parseError = this.documentXml.querySelector('parsererror');
        if (parseError) {
            throw new Error('Failed to parse document XML');
        }

        const body = this.documentXml.getElementsByTagNameNS(W_NS, 'body')[0];
        if (!body) {
            throw new Error('Invalid document: no body element found');
        }

        this.bodyElements = Array.from(body.children);
        this.sections = this._buildTree();
        this._scanPlaceholders();

        return {
            sections: this.sections,
            placeholders: this.placeholders,
            formulas: this.formulas,
        };
    }

    /**
     * Get HTML preview using mammoth.js
     * @param {File} file - The original .docx file
     * @returns {string} HTML string
     */
    async getPreviewHtml(file) {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.convertToHtml({ arrayBuffer });
        return result.value;
    }

    /**
     * Generate a new .docx with only selected sections
     * @param {Array} sections - The section tree (with checked state)
     * @param {Object} variables - Map of variable name → value
     * @returns {Blob} The generated .docx file
     */
    async generate(sections, variables = {}) {
        // Collect indices of body elements to include
        const selectedIndices = new Set();

        // Always include preamble
        for (const idx of this.preambleIndices) {
            selectedIndices.add(idx);
        }

        // Collect from selected sections
        this._collectSelectedIndices(sections, selectedIndices);

        // Parse a fresh copy of the XML so we don't mutate our working copy
        const parser = new DOMParser();
        const doc = parser.parseFromString(this.rawDocXml, 'application/xml');
        const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
        const children = Array.from(body.children);

        // Remove unselected children (iterate backwards to preserve indices)
        for (let i = children.length - 1; i >= 0; i--) {
            const child = children[i];
            // Always keep the final sectPr (document-level section properties)
            if (child.localName === 'sectPr' && child.namespaceURI === W_NS) continue;
            if (!selectedIndices.has(i)) {
                body.removeChild(child);
            }
        }

        // Merge split runs before replacement.
        // Word frequently splits text like <<CLIENT NAME>> across multiple
        // <w:r> elements for internal tracking (spell-check, revision history).
        // This makes regex replacement fail because the placeholder isn't
        // contiguous in the XML. We fix it by merging runs back together.
        this._mergeAdjacentRuns(doc);
        this._fixSplitPlaceholders(doc);

        // Serialize and do string-level replacement
        const serializer = new XMLSerializer();
        let xmlString = this._replaceInXmlString(
            serializer.serializeToString(doc), variables
        );

        // Build the new ZIP, also replacing placeholders in headers/footers
        const newZip = new JSZip();
        for (const [path, file] of Object.entries(this.zip.files)) {
            if (file.dir) continue;
            if (path === 'word/document.xml') {
                newZip.file(path, xmlString);
            } else if (/^word\/(header|footer)\d+\.xml$/.test(path)) {
                // Process headers and footers for placeholder replacement too
                let partXml = await file.async('string');
                const partDoc = parser.parseFromString(partXml, 'application/xml');
                this._mergeAdjacentRuns(partDoc);
                this._fixSplitPlaceholders(partDoc);
                partXml = this._replaceInXmlString(
                    serializer.serializeToString(partDoc), variables
                );
                newZip.file(path, partXml);
            } else {
                newZip.file(path, await file.async('uint8array'));
            }
        }

        return newZip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        });
    }

    // ── Private Methods ──

    /**
     * Build a tree of sections from the document heading structure
     */
    _buildTree() {
        const root = { children: [], level: 0 };
        const stack = [root];
        let counter = 0;
        let foundFirstHeading = false;
        let pendingIndices = [];

        this.preambleIndices = [];

        for (let i = 0; i < this.bodyElements.length; i++) {
            const el = this.bodyElements[i];

            // Skip the final sectPr
            if (el.localName === 'sectPr' && el.namespaceURI === W_NS) continue;

            const level = this._getHeadingLevel(el);

            if (level > 0) {
                // Assign pending content to current top-of-stack section
                if (stack.length > 1) {
                    stack[stack.length - 1].elementIndices.push(...pendingIndices);
                } else if (!foundFirstHeading) {
                    this.preambleIndices.push(...pendingIndices);
                }
                pendingIndices = [];
                foundFirstHeading = true;

                // Pop stack to find the right parent
                while (stack.length > 1 && stack[stack.length - 1].level >= level) {
                    stack.pop();
                }

                const section = {
                    id: `section-${counter++}`,
                    level,
                    title: this._getTextContent(el),
                    checked: true,
                    children: [],
                    elementIndices: [i],
                };

                stack[stack.length - 1].children.push(section);
                stack.push(section);
            } else {
                if (!foundFirstHeading) {
                    this.preambleIndices.push(i);
                } else {
                    pendingIndices.push(i);
                }
            }
        }

        // Assign any remaining pending content
        if (stack.length > 1) {
            stack[stack.length - 1].elementIndices.push(...pendingIndices);
        } else {
            this.preambleIndices.push(...pendingIndices);
        }

        return root.children;
    }

    /**
     * Determine the heading level (1-9) of a paragraph element, or 0 if not a heading
     */
    _getHeadingLevel(el) {
        // Only check w:p elements
        if (el.localName !== 'p' || el.namespaceURI !== W_NS) return 0;

        const pPr = el.getElementsByTagNameNS(W_NS, 'pPr')[0];
        if (!pPr) return 0;

        const pStyle = pPr.getElementsByTagNameNS(W_NS, 'pStyle')[0];
        if (pStyle) {
            const val = pStyle.getAttributeNS(W_NS, 'val') || pStyle.getAttribute('w:val');
            if (val) {
                // Match "Heading1", "Heading 1", "heading1", "heading 1"
                const match = val.match(/^[Hh]eading\s?(\d)$/);
                if (match) return parseInt(match[1]);
            }
        }

        // Fallback: check outlineLvl
        const outlineLvl = pPr.getElementsByTagNameNS(W_NS, 'outlineLvl')[0];
        if (outlineLvl) {
            const val = outlineLvl.getAttributeNS(W_NS, 'val') || outlineLvl.getAttribute('w:val');
            if (val !== null && val !== undefined) {
                const lvl = parseInt(val);
                if (lvl >= 0 && lvl <= 8) return lvl + 1; // outlineLvl is 0-based
            }
        }

        return 0;
    }

    /**
     * Extract the text content from a paragraph element
     */
    _getTextContent(el) {
        const texts = el.getElementsByTagNameNS(W_NS, 't');
        return Array.from(texts).map(t => t.textContent).join('');
    }

    /**
     * Scan all body elements for placeholder variables and formulas
     */
    _scanPlaceholders() {
        this.placeholders = [];
        this.formulas = [];
        const seenVars = new Set();
        const seenFormulas = new Set();

        for (const el of this.bodyElements) {
            const text = this._getTextContent(el);

            // Find formulas first
            let match;
            FORMULA_RE.lastIndex = 0;
            while ((match = FORMULA_RE.exec(text)) !== null) {
                if (!seenFormulas.has(match[1])) {
                    seenFormulas.add(match[1]);
                    this.formulas.push({ name: match[1], expression: match[2].trim() });
                }
            }

            // Find variable placeholders (exclude formulas)
            PLACEHOLDER_RE.lastIndex = 0;
            while ((match = PLACEHOLDER_RE.exec(text)) !== null) {
                const name = match[1].trim();
                if (!seenVars.has(name) && !seenFormulas.has(name)) {
                    seenVars.add(name);
                    this.placeholders.push(name);
                }
            }
        }
    }

    /**
     * Replace placeholders and formulas in a serialized XML string.
     * Shared by document.xml and header/footer processing.
     */
    _replaceInXmlString(xmlString, variables) {
        if (variables && Object.keys(variables).length > 0) {
            for (const [name, value] of Object.entries(variables)) {
                const escaped = value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
                const pattern = new RegExp(`&lt;&lt;${this._escapeRegex(name)}&gt;&gt;`, 'g');
                xmlString = xmlString.replace(pattern, escaped);
                const rawPattern = new RegExp(`<<${this._escapeRegex(name)}>>`, 'g');
                xmlString = xmlString.replace(rawPattern, escaped);
            }
        }
        if (this.formulas.length > 0) {
            xmlString = this._evaluateFormulas(xmlString, variables);
        }
        return xmlString;
    }

    // ── Run Merging ──
    // Word splits text across multiple <w:r> elements for internal reasons
    // (spell-check boundaries, revision tracking, editing cursor positions).
    // A placeholder like <<CLIENT NAME>> can become:
    //   <w:r><w:t><<</w:t></w:r>
    //   <w:r><w:t>CLIENT NAME</w:t></w:r>
    //   <w:r><w:t>>></w:t></w:r>
    // These methods reassemble split runs so placeholders are contiguous.

    /**
     * Pass 1: Merge adjacent runs that have identical formatting (rPr).
     * This handles the most common case — Word splitting text for no
     * visible reason. Safe because formatting is preserved exactly.
     */
    _mergeAdjacentRuns(doc) {
        const paragraphs = doc.getElementsByTagNameNS(W_NS, 'p');
        for (const p of Array.from(paragraphs)) {
            const runs = this._getDirectChildRuns(p);
            if (runs.length < 2) continue;

            let i = 0;
            while (i < runs.length - 1) {
                if (this._runPropsMatch(runs[i], runs[i + 1])) {
                    const tCurr = this._getOrCreateT(runs[i]);
                    const tNext = runs[i + 1].getElementsByTagNameNS(W_NS, 't');
                    if (tCurr && tNext.length > 0) {
                        tCurr.textContent += Array.from(tNext).map(t => t.textContent).join('');
                        tCurr.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
                    }
                    p.removeChild(runs[i + 1]);
                    runs.splice(i + 1, 1);
                } else {
                    i++;
                }
            }
        }
    }

    /**
     * Pass 2: Find placeholders that still span multiple (differently-formatted)
     * runs and merge just those runs. Uses the first run's formatting.
     */
    _fixSplitPlaceholders(doc) {
        const paragraphs = doc.getElementsByTagNameNS(W_NS, 'p');
        for (const p of Array.from(paragraphs)) {
            const runs = this._getDirectChildRuns(p);
            if (runs.length < 2) continue;

            const runTexts = runs.map(r => this._getRunText(r));
            const fullText = runTexts.join('');
            if (!fullText.includes('<<') || !fullText.includes('>>')) continue;

            // Build character → run index mapping
            const charToRun = [];
            for (let ri = 0; ri < runTexts.length; ri++) {
                for (let ci = 0; ci < runTexts[ri].length; ci++) {
                    charToRun.push(ri);
                }
            }

            // Find placeholders that span multiple runs
            const allRe = /<<[^>]*>>/g;
            let match;
            const mergeRanges = [];

            while ((match = allRe.exec(fullText)) !== null) {
                const startRun = charToRun[match.index];
                const endRun = charToRun[match.index + match[0].length - 1];
                if (startRun !== endRun) {
                    mergeRanges.push({ start: startRun, end: endRun });
                }
            }

            if (mergeRanges.length === 0) continue;

            // Merge in reverse order to preserve indices
            for (const range of mergeRanges.reverse()) {
                const keepRun = runs[range.start];
                const keepT = this._getOrCreateT(keepRun);
                if (!keepT) continue;

                let merged = runTexts[range.start];
                for (let i = range.start + 1; i <= range.end; i++) {
                    merged += runTexts[i];
                    p.removeChild(runs[i]);
                }
                keepT.textContent = merged;
                keepT.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
                runs.splice(range.start + 1, range.end - range.start);
                // Update runTexts to match
                runTexts.splice(range.start, range.end - range.start + 1, merged);
            }
        }
    }

    /** Get direct child <w:r> elements of a paragraph (not from nested structures) */
    _getDirectChildRuns(p) {
        const runs = [];
        for (const child of Array.from(p.childNodes)) {
            if (child.nodeType === 1 && child.localName === 'r' && child.namespaceURI === W_NS) {
                runs.push(child);
            }
        }
        return runs;
    }

    /** Get the concatenated text of all <w:t> elements in a run */
    _getRunText(run) {
        const texts = run.getElementsByTagNameNS(W_NS, 't');
        return Array.from(texts).map(t => t.textContent).join('');
    }

    /** Get the first <w:t> in a run, or create one if missing */
    _getOrCreateT(run) {
        const existing = run.getElementsByTagNameNS(W_NS, 't')[0];
        if (existing) return existing;
        const doc = run.ownerDocument;
        const t = doc.createElementNS(W_NS, 'w:t');
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        run.appendChild(t);
        return t;
    }

    /** Check if two runs have identical formatting (rPr) */
    _runPropsMatch(run1, run2) {
        const rPr1 = run1.getElementsByTagNameNS(W_NS, 'rPr')[0];
        const rPr2 = run2.getElementsByTagNameNS(W_NS, 'rPr')[0];
        if (!rPr1 && !rPr2) return true;
        if (!rPr1 || !rPr2) return false;
        const s = new XMLSerializer();
        return s.serializeToString(rPr1) === s.serializeToString(rPr2);
    }

    /**
     * Recursively collect element indices from checked sections
     */
    _collectSelectedIndices(sections, indexSet) {
        for (const section of sections) {
            if (section.checked) {
                for (const idx of section.elementIndices) {
                    indexSet.add(idx);
                }
                // Include all children's elements if parent is checked
                this._collectSelectedIndices(section.children, indexSet);
            }
        }
    }

    /**
     * Evaluate formula placeholders and replace them in the XML
     */
    _evaluateFormulas(xmlString, variables) {
        // Build a context with all variable values
        const context = {};
        for (const [name, value] of Object.entries(variables || {})) {
            const num = parseFloat(value);
            context[name.toUpperCase()] = isNaN(num) ? 0 : num;
        }

        // Evaluate formulas in dependency order (simple: multiple passes)
        const resolved = {};
        let changed = true;
        let passes = 0;

        while (changed && passes < 10) {
            changed = false;
            passes++;
            for (const formula of this.formulas) {
                if (resolved[formula.name]) continue;
                try {
                    const value = this._safeEval(formula.expression, { ...context, ...resolved });
                    resolved[formula.name] = value;
                    changed = true;
                } catch {
                    // Dependency not yet resolved, try next pass
                }
            }
        }

        // Replace formula placeholders in XML
        for (const [name, value] of Object.entries(resolved)) {
            const formatted = typeof value === 'number'
                ? (Number.isInteger(value) ? value.toString() : value.toFixed(2))
                : String(value);
            const escaped = formatted.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
            // Match the full formula placeholder
            const pattern = new RegExp(`&lt;&lt;\\$${this._escapeRegex(name)}\\s*=[^&]*&gt;&gt;`, 'g');
            xmlString = xmlString.replace(pattern, escaped);
            const rawPattern = new RegExp(`<<\\$${this._escapeRegex(name)}\\s*=[^>]*>>`, 'g');
            xmlString = xmlString.replace(rawPattern, escaped);
        }

        return xmlString;
    }

    /**
     * Safely evaluate a math expression with given context variables
     */
    _safeEval(expression, context) {
        // Tokenize and evaluate simple math: +, -, *, /, (, ), numbers, variables
        const tokens = expression.match(/(\d+\.?\d*|\w+|[+\-*/().])/g);
        if (!tokens) throw new Error('Invalid expression');

        let expr = '';
        for (const token of tokens) {
            if (/^\d+\.?\d*$/.test(token)) {
                expr += token;
            } else if (/^\w+$/.test(token)) {
                const key = token.toUpperCase();
                if (key in context) {
                    expr += context[key];
                } else {
                    throw new Error(`Unknown variable: ${token}`);
                }
            } else if (['+', '-', '*', '/', '(', ')'].includes(token)) {
                expr += token;
            }
        }

        // Use Function constructor for safe math-only evaluation
        // The expression has been validated to contain only numbers and math operators
        const fn = new Function(`"use strict"; return (${expr});`);
        const result = fn();
        if (typeof result !== 'number' || !isFinite(result)) {
            throw new Error('Expression did not produce a valid number');
        }
        return result;
    }

    _escapeRegex(str) {
        return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
}
