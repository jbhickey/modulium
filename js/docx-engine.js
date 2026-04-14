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

        // Replace placeholders in the XML
        const serializer = new XMLSerializer();
        let xmlString = serializer.serializeToString(doc);

        // Replace variable placeholders
        if (variables && Object.keys(variables).length > 0) {
            for (const [name, value] of Object.entries(variables)) {
                // Placeholders might be split across XML runs, so we handle both cases:
                // 1. Simple case: placeholder is in a single text node
                const escaped = value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
                const pattern = new RegExp(`&lt;&lt;${this._escapeRegex(name)}&gt;&gt;`, 'g');
                xmlString = xmlString.replace(pattern, escaped);
                // 2. Also try the raw form (in case serializer didn't escape)
                const rawPattern = new RegExp(`<<${this._escapeRegex(name)}>>`, 'g');
                xmlString = xmlString.replace(rawPattern, escaped);
            }
        }

        // Evaluate and replace formulas
        if (this.formulas.length > 0) {
            xmlString = this._evaluateFormulas(xmlString, variables);
        }

        // Build the new ZIP
        const newZip = new JSZip();
        for (const [path, file] of Object.entries(this.zip.files)) {
            if (file.dir) continue;
            if (path === 'word/document.xml') {
                newZip.file(path, xmlString);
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
