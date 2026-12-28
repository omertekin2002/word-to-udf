/**
 * Merge Module
 * The page's MERGE section: a list of .udf files the user puts in order, and the one file
 * UdfMerger (js/udf-merger.js) makes of them. Nothing leaves the browser here either.
 */

// Messages for the merge failures UdfMerger tells apart with error.code
const MERGE_FAILURE_KEYS = {
    notUdf: 'merge.error.notUdf',
    damaged: 'merge.error.damaged',
    tooLarge: 'merge.error.tooLarge'
};

// Messages for what a merge didn't keep, by finding code (MERGE_FINDING_CODES)
const MERGE_FINDING_KEYS = {
    mergeSignatures: 'merge.notes.mergeSignatures',
    mergeHeaders: 'merge.notes.mergeHeaders',
    mergeOffsets: 'merge.notes.mergeOffsets',
    mergeUnshownText: 'merge.notes.mergeUnshownText',
    mergeParts: 'merge.notes.mergeParts',
    mergePageSetup: 'merge.notes.mergePageSetup',
    mergeFitted: 'merge.notes.mergeFitted',
    mergeBackground: 'merge.notes.mergeBackground',
    mergeDefaultFont: 'merge.notes.mergeDefaultFont'
};

/**
 * The merged file's name, in the current language: the first file's, then "-birlesik.udf" in
 * Turkish or "-merged.udf" in English
 * @param {string} firstName
 * @returns {string}
 */
function mergedFilename(firstName) {
    return t('merge.filename', { name: firstName.replace(/\.udf$/i, '') || 'document' });
}

class UdfMergeApp {
    constructor() {
        const find = id => document.getElementById(id);
        this.card = find('mergeCard');
        this.zone = find('mergeZone');
        this.input = find('mergeInput');
        this.files = find('mergeFiles');
        this.list = find('mergeList');
        this.pageBreaks = find('mergePageBreaks');
        this.mergeBtn = find('mergeBtn');
        this.needTwo = find('mergeNeedTwo');
        this.status = find('mergeStatus');
        this.result = find('mergeResult');
        this.output = find('mergeOutput');
        this.downloadBtn = find('mergeDownloadBtn');
        this.notes = find('mergeNotes');
        this.notesList = find('mergeNotesList');
        this.another = find('mergeAnother');
        this.error = find('mergeError');
        this.errorText = find('mergeErrorText');

        // The chosen files, in merge order: { id, file }. The id tells two files of one name apart
        this.entries = [];
        this.nextId = 1;
        this.merged = null;
        this.isMerging = false;
        // Bumped whenever the list or its options change; a merge whose number is no longer
        // current is of a list that is gone, and what it produces is dropped
        this.run = 0;
        this.bindEvents();
        this.render();
    }

    bindEvents() {
        this.input.addEventListener('change', () => {
            const files = Array.from(this.input.files);
            // Emptied, so choosing the same file again still counts as a change
            this.input.value = '';
            this.addFiles(files);
        });
        for (const type of ['dragover', 'dragleave', 'drop']) {
            this.zone.addEventListener(type, event => {
                event.preventDefault();
                event.stopPropagation();
                this.zone.classList.toggle('drag-over', type === 'dragover');
                if (type === 'drop') this.addFiles(Array.from(event.dataTransfer.files));
            });
        }
        this.pageBreaks.addEventListener('change', () => this.clearResult());
        this.mergeBtn.addEventListener('click', () => this.handleMerge());
        this.downloadBtn.addEventListener('click', () => {
            if (this.merged) downloadBlob(this.merged.blob, this.merged.filename);
        });
        this.another.addEventListener('click', () => this.handleStartAgain());
    }

    /** Add files to the end of the list; those that aren't .udf are named in a message */
    addFiles(files) {
        if (files.length === 0) return;
        const accepted = files.filter(file => /\.udf$/i.test(file.name));
        const refused = files.filter(file => !accepted.includes(file));
        if (accepted.length > 0) {
            this.clearResult();
            this.entries.push(...accepted.map(file => ({ id: this.nextId++, file })));
            this.render();
            this.say('merge.added', { count: this.entries.length });
        }
        if (refused.length > 0) {
            this.showError('merge.error.wrongType', { names: refused.map(file => file.name).join(', ') });
        } else {
            this.hideError();
        }
    }

    /**
     * Move a file up or down the list, keeping the focus on the button that did it
     * @param {number} id
     * @param {number} step - -1 for up, 1 for down
     */
    move(id, step) {
        const from = this.entries.findIndex(entry => entry.id === id);
        const to = from + step;
        if (from < 0 || to < 0 || to >= this.entries.length) return;
        const [entry] = this.entries.splice(from, 1);
        this.entries.splice(to, 0, entry);
        this.clearResult();
        this.hideError();
        this.render();
        const [up, down] = this.list.children[to].querySelectorAll('.merge-move');
        const used = step < 0 ? up : down;
        // At the end of the list its button is disabled and can't hold the focus
        (used.disabled ? (step < 0 ? down : up) : used).focus();
        this.say('merge.moved', { name: entry.file.name, position: to + 1 });
    }

    remove(id) {
        const at = this.entries.findIndex(entry => entry.id === id);
        if (at < 0) return;
        const [entry] = this.entries.splice(at, 1);
        this.clearResult();
        this.hideError();
        this.render();
        // The next file's button takes the place of the one that went, else adding files is next
        const next = this.list.children[Math.min(at, this.entries.length - 1)];
        (next ? next.querySelector('.merge-remove') : this.input).focus();
        this.say('merge.removed', { name: entry.file.name, count: this.entries.length });
    }

    /** Write the list, and allow merging once it has two files */
    render() {
        this.list.replaceChildren(...this.entries.map((entry, i) => this.listItem(entry, i)));
        this.files.classList.toggle('hidden', this.entries.length === 0);
        this.updateButton();
    }

    updateButton() {
        this.mergeBtn.disabled = this.entries.length < 2 || this.isMerging;
        this.needTwo.classList.toggle('hidden', this.entries.length !== 1);
    }

    /**
     * A file in the list: its name and size, and buttons to move and remove it. The name is the
     * user's, so it only ever goes in through textContent.
     */
    listItem({ id, file }, i) {
        const item = document.createElement('li');
        item.className = 'merge-item';
        const details = document.createElement('div');
        details.className = 'file-details';
        const name = document.createElement('p');
        name.className = 'file-name merge-file-name';
        name.textContent = file.name;
        const size = document.createElement('p');
        size.className = 'file-size';
        setTranslatedText(size, 'fileSize.shown', { size: { fileSize: file.size } });
        details.append(name, size);

        const buttons = document.createElement('div');
        buttons.className = 'merge-item-buttons';
        const button = (className, key, label, onClick) => {
            const element = document.createElement('button');
            element.type = 'button';
            element.className = `remove-file ${className}`;
            element.append(label);
            // Its name says which file it is for, in the page's language
            const text = document.createElement('span');
            text.className = 'visually-hidden';
            setTranslatedText(text, key, { name: file.name });
            element.append(text);
            element.addEventListener('click', onClick);
            buttons.appendChild(element);
            return element;
        };
        const symbol = character => {
            const element = document.createElement('span');
            element.setAttribute('aria-hidden', 'true');
            element.textContent = character;
            return element;
        };
        button('merge-move', 'merge.moveUp', symbol('▲'), () => this.move(id, -1)).disabled = i === 0;
        button('merge-move', 'merge.moveDown', symbol('▼'), () => this.move(id, 1)).disabled = i === this.entries.length - 1;
        const removeLabel = symbol('');
        setTranslatedText(removeLabel, 'merge.removeShort');
        button('merge-remove', 'merge.remove', removeLabel, () => this.remove(id));
        item.append(details, buttons);
        return item;
    }

    async handleMerge() {
        if (this.entries.length < 2 || this.isMerging) return;
        this.clearResult();
        this.hideError();
        const run = this.run;
        const files = this.entries.map(entry => entry.file);
        const filename = mergedFilename(files[0].name);
        const hadFocus = document.activeElement === this.mergeBtn;
        this.isMerging = true;
        this.updateButton();
        this.say('merge.working');
        try {
            // Let the browser paint that it is working
            await nextFrame();
            const { blob, findings } = await this.createMerger().merge(files, { pageBreaks: this.pageBreaks.checked });
            this.isMerging = false;
            this.updateButton();
            if (run !== this.run) return;
            this.merged = { blob, filename };
            setTranslatedText(this.output, 'merge.output', { output: filename });
            this.showNotes(findings);
            this.result.classList.remove('hidden');
            if (hadFocus) this.downloadBtn.focus();
            if (findings.length > 0) this.say('merge.announce', { count: findings.length });
            else this.say('merge.success');
        } catch (error) {
            const isNamed = Boolean(error) && Object.prototype.hasOwnProperty.call(MERGE_FAILURE_KEYS, error.code);
            // Saved again, moved or deleted since they were added: all of them, so none is left for the next try
            const unreadable = [];
            const names = mergeFileNames(files);
            if (!isNamed) for (const [i, file] of files.entries()) if (await isUnreadableFile(file)) unreadable.push(names[i]);
            this.isMerging = false;
            this.updateButton();
            if (run !== this.run) return;
            console.error('Merge error:', error);
            this.clearStatus();
            if (unreadable.length > 0) this.showError('merge.error.fileChanged', { names: unreadable.join(', ') });
            else this.showError(isNamed ? MERGE_FAILURE_KEYS[error.code] : 'merge.error.generic', { name: (error && error.file) || '' });
            if (hadFocus) this.mergeBtn.focus();
        }
    }

    createMerger() {
        return new UdfMerger();
    }

    handleStartAgain() {
        this.entries = [];
        this.clearResult();
        this.clearStatus();
        this.hideError();
        this.render();
        this.input.focus();
    }

    /** List what the merged file doesn't keep, each with the files it was in */
    showNotes(findings) {
        this.notesList.replaceChildren();
        for (const { code, files } of findings) {
            const item = document.createElement('li');
            item.className = 'conversion-note';
            item.dataset.code = code;
            const message = document.createElement('p');
            message.className = 'conversion-note-text';
            setTranslatedText(message, MERGE_FINDING_KEYS[code]);
            const label = document.createElement('p');
            label.className = 'conversion-note-examples-label';
            setTranslatedText(label, 'merge.notesFiles');
            const names = document.createElement('ul');
            names.className = 'conversion-note-examples';
            for (const file of files) {
                const name = document.createElement('li');
                name.textContent = file;
                names.appendChild(name);
            }
            item.append(message, label, names);
            this.notesList.appendChild(item);
        }
        this.notes.classList.toggle('hidden', findings.length === 0);
    }

    /** Drop the merged file: the list it was made from has changed */
    clearResult() {
        this.run++;
        this.merged = null;
        this.result.classList.add('hidden');
        this.notesList.replaceChildren();
    }

    /** Tell screen readers what just happened */
    say(key, params) {
        setTranslatedText(this.status, key, params);
    }

    clearStatus() {
        delete this.status.dataset.i18n;
        delete this.status.dataset.i18nParams;
        this.status.textContent = '';
    }

    showError(key, params) {
        setTranslatedText(this.errorText, key, params);
        this.error.classList.remove('hidden');
    }

    hideError() {
        this.error.classList.add('hidden');
    }
}

// Initialize once the DOM is ready
document.addEventListener('DOMContentLoaded', () => {
    window.mergeApp = new UdfMergeApp();
});
