/**
 * Modulium — Application Logic
 *
 * Handles UI interactions: file loading, tree rendering, checkbox propagation,
 * preview updates, preset management, variable forms, and document generation.
 */

(function () {
    'use strict';

    // ── State ──

    const state = {
        engine: new DocxEngine(),
        file: null,
        sections: [],
        placeholders: [],
        formulas: [],
        previewHtml: '',
        previewSections: [],
        variables: {},
        presets: JSON.parse(localStorage.getItem('modulium-presets') || '{}'),
    };

    // ── DOM References ──

    const $ = (sel) => document.querySelector(sel);
    const $$ = (sel) => document.querySelectorAll(sel);

    const els = {
        dropZone: $('#drop-zone'),
        dropArea: $('#drop-area'),
        workspace: $('#workspace'),
        fileInput: $('#file-input'),
        fileName: $('#file-name'),
        btnOpen: $('#btn-open'),
        btnGenerate: $('#btn-generate'),
        btnSelectAll: $('#btn-select-all'),
        btnSelectNone: $('#btn-select-none'),
        sectionTree: $('#section-tree'),
        previewPane: $('#preview-pane'),
        sectionCount: $('#section-count'),
        variablesBar: $('#variables-bar'),
        variablesForm: $('#variables-form'),
        varCount: $('#var-count'),
        presetSelect: $('#preset-select'),
        btnSavePreset: $('#btn-save-preset'),
        btnLoadPreset: $('#btn-load-preset'),
        btnDeletePreset: $('#btn-delete-preset'),
        toast: $('#toast'),
        loadingOverlay: $('#loading-overlay'),
        loadingText: $('#loading-text'),
    };

    // ── Initialization ──

    function init() {
        // File opening
        els.btnOpen.addEventListener('click', () => els.fileInput.click());
        els.dropArea.addEventListener('click', () => els.fileInput.click());
        els.fileInput.addEventListener('change', handleFileSelect);

        // Drag and drop
        document.addEventListener('dragover', handleDragOver);
        document.addEventListener('dragleave', handleDragLeave);
        document.addEventListener('drop', handleDrop);

        // Actions
        els.btnGenerate.addEventListener('click', handleGenerate);
        els.btnSelectAll.addEventListener('click', () => setAllChecked(true));
        els.btnSelectNone.addEventListener('click', () => setAllChecked(false));

        // Presets
        els.btnSavePreset.addEventListener('click', handleSavePreset);
        els.btnLoadPreset.addEventListener('click', handleLoadPreset);
        els.btnDeletePreset.addEventListener('click', handleDeletePreset);

        // Keyboard shortcuts
        document.addEventListener('keydown', (e) => {
            if (e.ctrlKey && e.key === 'o') {
                e.preventDefault();
                els.fileInput.click();
            }
            if (e.ctrlKey && e.key === 'g' && state.file) {
                e.preventDefault();
                handleGenerate();
            }
        });
    }

    // ── File Handling ──

    function handleFileSelect(e) {
        const file = e.target.files[0];
        if (file) loadFile(file);
    }

    function handleDragOver(e) {
        e.preventDefault();
        e.stopPropagation();
        document.body.classList.add('drop-active');
    }

    function handleDragLeave(e) {
        e.preventDefault();
        e.stopPropagation();
        if (!e.relatedTarget || !document.body.contains(e.relatedTarget)) {
            document.body.classList.remove('drop-active');
        }
    }

    function handleDrop(e) {
        e.preventDefault();
        e.stopPropagation();
        document.body.classList.remove('drop-active');

        const file = e.dataTransfer.files[0];
        if (file && file.name.endsWith('.docx')) {
            loadFile(file);
        } else {
            showToast('Please drop a .docx file');
        }
    }

    async function loadFile(file) {
        showLoading('Parsing document...');
        try {
            state.file = file;
            const result = await state.engine.load(file);
            state.sections = result.sections;
            state.placeholders = result.placeholders;
            state.formulas = result.formulas;

            // Reset variables
            state.variables = {};
            for (const name of state.placeholders) {
                state.variables[name] = '';
            }

            // Get preview HTML
            showLoading('Generating preview...');
            state.previewHtml = await state.engine.getPreviewHtml(file);
            state.previewSections = splitPreviewHtml(state.previewHtml);

            // Show workspace
            els.dropZone.classList.add('hidden');
            els.workspace.classList.remove('hidden');
            els.btnGenerate.disabled = false;
            els.btnSavePreset.disabled = false;

            // Update UI
            els.fileName.textContent = file.name;
            els.fileName.classList.remove('hidden');

            renderTree();
            renderVariables();
            updatePreview();
            updatePresets();

            showToast(`Loaded ${state.sections.length} top-level sections`);
        } catch (err) {
            console.error('Load error:', err);
            showToast(`Error: ${err.message}`);
        } finally {
            hideLoading();
        }
    }

    // ── Tree Rendering ──

    function renderTree() {
        els.sectionTree.innerHTML = '';
        for (const section of state.sections) {
            els.sectionTree.appendChild(createTreeNode(section, 0));
        }
        updateSectionCount();
    }

    function createTreeNode(section, depth) {
        const node = document.createElement('div');
        node.className = 'tree-node';
        node.dataset.id = section.id;

        const item = document.createElement('div');
        item.className = `tree-item${section.checked ? '' : ' unchecked'}`;
        item.style.paddingLeft = `${depth * 16 + 4}px`;

        const checkbox = document.createElement('input');
        checkbox.type = 'checkbox';
        checkbox.className = 'tree-checkbox';
        checkbox.checked = section.checked;
        checkbox.addEventListener('change', () => {
            toggleSection(section, checkbox.checked);
            renderTree();
            updatePreview();
        });

        const badge = document.createElement('span');
        badge.className = `heading-badge h${section.level}`;
        badge.textContent = `H${section.level}`;

        const label = document.createElement('span');
        label.className = `tree-label level-${section.level}`;
        label.textContent = section.title || '(untitled)';

        // Click label to toggle
        label.addEventListener('click', () => {
            checkbox.checked = !checkbox.checked;
            toggleSection(section, checkbox.checked);
            renderTree();
            updatePreview();
        });

        item.appendChild(checkbox);
        item.appendChild(badge);
        item.appendChild(label);
        node.appendChild(item);

        if (section.children.length > 0) {
            const childContainer = document.createElement('div');
            childContainer.className = 'tree-children';
            for (const child of section.children) {
                childContainer.appendChild(createTreeNode(child, depth + 1));
            }
            node.appendChild(childContainer);
        }

        // Set indeterminate state
        updateCheckboxState(checkbox, section);

        return node;
    }

    function toggleSection(section, checked) {
        section.checked = checked;
        // Cascade to children
        setChildrenChecked(section.children, checked);
        // Update parent chain
        updateParentState(state.sections);
    }

    function setChildrenChecked(children, checked) {
        for (const child of children) {
            child.checked = checked;
            setChildrenChecked(child.children, checked);
        }
    }

    function updateParentState(sections) {
        for (const section of sections) {
            if (section.children.length > 0) {
                updateParentState(section.children);
                const allChecked = section.children.every(c => c.checked);
                const someChecked = section.children.some(c => c.checked);
                if (allChecked) {
                    section.checked = true;
                    section._indeterminate = false;
                } else if (someChecked) {
                    section.checked = true;
                    section._indeterminate = true;
                } else {
                    section.checked = false;
                    section._indeterminate = false;
                }
            }
        }
    }

    function updateCheckboxState(checkbox, section) {
        if (section._indeterminate) {
            checkbox.indeterminate = true;
        }
    }

    function setAllChecked(checked) {
        function walk(sections) {
            for (const s of sections) {
                s.checked = checked;
                s._indeterminate = false;
                walk(s.children);
            }
        }
        walk(state.sections);
        renderTree();
        updatePreview();
    }

    function updateSectionCount() {
        let total = 0;
        let selected = 0;
        function count(sections) {
            for (const s of sections) {
                total++;
                if (s.checked) selected++;
                count(s.children);
            }
        }
        count(state.sections);
        els.sectionCount.textContent = `${selected} / ${total} sections`;
    }

    // ── Preview ──

    function splitPreviewHtml(html) {
        const container = document.createElement('div');
        container.innerHTML = html;
        const blocks = [];
        let current = null;

        for (const child of Array.from(container.children)) {
            const headingMatch = child.tagName && child.tagName.match(/^H(\d)$/i);
            if (headingMatch) {
                if (current) blocks.push(current);
                current = {
                    level: parseInt(headingMatch[1]),
                    title: child.textContent.trim(),
                    html: child.outerHTML,
                };
            } else if (current) {
                current.html += child.outerHTML;
            } else {
                // Preamble
                blocks.push({
                    level: 0,
                    title: '__preamble__',
                    html: child.outerHTML,
                });
            }
        }
        if (current) blocks.push(current);
        return blocks;
    }

    function updatePreview() {
        // Build a flat list of checked section titles for matching
        const checkedTitles = new Set();
        function collectChecked(sections) {
            for (const s of sections) {
                if (s.checked) checkedTitles.add(normalizeTitle(s.title));
                collectChecked(s.children);
            }
        }
        collectChecked(state.sections);

        // Filter preview sections
        let html = '';
        for (const block of state.previewSections) {
            if (block.title === '__preamble__') {
                html += block.html;
            } else if (checkedTitles.has(normalizeTitle(block.title))) {
                html += block.html;
            }
        }

        if (!html) {
            html = '<p class="text-gray-400 italic">No sections selected</p>';
        }

        // Highlight placeholders in preview
        html = html.replace(PLACEHOLDER_RE, (match, name) => {
            const value = state.variables[name.trim()];
            if (value) {
                return `<span class="placeholder-filled">${escapeHtml(value)}</span>`;
            }
            return `<span class="placeholder-highlight">${escapeHtml(match)}</span>`;
        });

        els.previewPane.innerHTML = html;
        updateSectionCount();
    }

    function normalizeTitle(title) {
        return (title || '').trim().toLowerCase().replace(/\s+/g, ' ');
    }

    // ── Variables ──

    function renderVariables() {
        if (state.placeholders.length === 0 && state.formulas.length === 0) {
            els.variablesBar.classList.add('hidden');
            return;
        }

        els.variablesBar.classList.remove('hidden');
        els.varCount.textContent = `${state.placeholders.length} fields, ${state.formulas.length} formulas`;
        els.variablesForm.innerHTML = '';

        for (const name of state.placeholders) {
            const field = document.createElement('div');
            field.className = 'var-field';

            const label = document.createElement('label');
            label.textContent = name;

            const input = document.createElement('input');
            input.type = 'text';
            input.placeholder = name;
            input.value = state.variables[name] || '';
            input.addEventListener('input', (e) => {
                state.variables[name] = e.target.value;
                input.classList.toggle('empty-warning', false);
                updatePreview();
            });

            field.appendChild(label);
            field.appendChild(input);
            els.variablesForm.appendChild(field);
        }

        // Show formulas as read-only info
        for (const formula of state.formulas) {
            const field = document.createElement('div');
            field.className = 'var-field';

            const label = document.createElement('label');
            label.textContent = `$${formula.name}`;
            label.style.color = '#6d28d9';

            const info = document.createElement('input');
            info.type = 'text';
            info.value = formula.expression;
            info.disabled = true;
            info.style.background = '#f5f3ff';
            info.style.borderColor = '#c4b5fd';
            info.style.color = '#6d28d9';

            field.appendChild(label);
            field.appendChild(info);
            els.variablesForm.appendChild(field);
        }
    }

    // ── Generation ──

    async function handleGenerate() {
        // Check for unfilled variables
        const unfilled = state.placeholders.filter(name => !state.variables[name]);
        if (unfilled.length > 0) {
            // Highlight empty fields
            for (const input of els.variablesForm.querySelectorAll('input:not([disabled])')) {
                const name = input.placeholder;
                if (!state.variables[name]) {
                    input.classList.add('empty-warning');
                }
            }
            const proceed = confirm(
                `${unfilled.length} variable(s) are unfilled:\n\n${unfilled.map(n => `  - ${n}`).join('\n')}\n\nGenerate anyway? Unfilled placeholders will remain as-is.`
            );
            if (!proceed) return;
        }

        showLoading('Generating document...');
        try {
            const blob = await state.engine.generate(state.sections, state.variables);

            // Download the file
            const baseName = state.engine.fileName.replace(/\.docx$/i, '');
            const outputName = `${baseName}_generated.docx`;

            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = outputName;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);

            showToast(`Generated: ${outputName}`);
        } catch (err) {
            console.error('Generation error:', err);
            showToast(`Error: ${err.message}`);
        } finally {
            hideLoading();
        }
    }

    // ── Presets ──

    function updatePresets() {
        const masterKey = state.engine.fileName;
        const presets = state.presets[masterKey] || {};
        const names = Object.keys(presets);

        els.presetSelect.innerHTML = '';
        if (names.length === 0) {
            const opt = document.createElement('option');
            opt.value = '';
            opt.textContent = 'No presets saved';
            els.presetSelect.appendChild(opt);
            els.presetSelect.disabled = true;
            els.btnLoadPreset.disabled = true;
            els.btnDeletePreset.disabled = true;
        } else {
            els.presetSelect.disabled = false;
            els.btnLoadPreset.disabled = false;
            els.btnDeletePreset.disabled = false;
            for (const name of names) {
                const opt = document.createElement('option');
                opt.value = name;
                opt.textContent = name;
                els.presetSelect.appendChild(opt);
            }
        }
    }

    function handleSavePreset() {
        const name = prompt('Preset name:');
        if (!name || !name.trim()) return;

        const masterKey = state.engine.fileName;
        if (!state.presets[masterKey]) state.presets[masterKey] = {};

        // Save which section IDs are checked
        const checkedIds = [];
        function collect(sections) {
            for (const s of sections) {
                if (s.checked) checkedIds.push(s.id);
                collect(s.children);
            }
        }
        collect(state.sections);

        state.presets[masterKey][name.trim()] = {
            checkedIds,
            variables: { ...state.variables },
        };

        localStorage.setItem('modulium-presets', JSON.stringify(state.presets));
        updatePresets();
        els.presetSelect.value = name.trim();
        showToast(`Preset "${name.trim()}" saved`);
    }

    function handleLoadPreset() {
        const masterKey = state.engine.fileName;
        const name = els.presetSelect.value;
        const preset = state.presets[masterKey]?.[name];
        if (!preset) return;

        const checkedSet = new Set(preset.checkedIds);

        function apply(sections) {
            for (const s of sections) {
                s.checked = checkedSet.has(s.id);
                s._indeterminate = false;
                apply(s.children);
            }
        }
        apply(state.sections);
        updateParentState(state.sections);

        // Restore variables
        if (preset.variables) {
            state.variables = { ...preset.variables };
        }

        renderTree();
        renderVariables();
        updatePreview();
        showToast(`Loaded preset "${name}"`);
    }

    function handleDeletePreset() {
        const masterKey = state.engine.fileName;
        const name = els.presetSelect.value;
        if (!name) return;
        if (!confirm(`Delete preset "${name}"?`)) return;

        delete state.presets[masterKey][name];
        localStorage.setItem('modulium-presets', JSON.stringify(state.presets));
        updatePresets();
        showToast(`Deleted preset "${name}"`);
    }

    // ── UI Helpers ──

    function showToast(message, duration = 3000) {
        els.toast.textContent = message;
        els.toast.classList.add('toast-visible');
        clearTimeout(showToast._timer);
        showToast._timer = setTimeout(() => {
            els.toast.classList.remove('toast-visible');
        }, duration);
    }

    function showLoading(text) {
        els.loadingText.textContent = text;
        els.loadingOverlay.classList.remove('hidden');
    }

    function hideLoading() {
        els.loadingOverlay.classList.add('hidden');
    }

    function escapeHtml(str) {
        const div = document.createElement('div');
        div.textContent = str;
        return div.innerHTML;
    }

    // ── Boot ──

    init();

})();
