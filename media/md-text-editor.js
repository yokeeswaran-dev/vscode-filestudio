// @ts-check
// The parts of CodeMirror that Text edit uses (section MARKDOWN: TEXT EDIT of viewer.js), loaded as one lazy chunk. A file of its own:
// `import('@codemirror/…')` keeps everything of a package, also the HTML, CSS and JavaScript languages that lang-markdown brings.
export { Compartment, ChangeSet, EditorSelection, EditorState, Prec, StateEffect, StateField, Text, Transaction, countColumn } from '@codemirror/state';
export { Decoration, EditorView, drawSelection, dropCursor, highlightActiveLine, highlightActiveLineGutter, keymap, lineNumbers, rectangularSelection } from '@codemirror/view';
export { defaultKeymap, indentLess, indentMore, insertNewlineKeepIndent } from '@codemirror/commands';
export { ensureSyntaxTree, indentUnit, Language, syntaxHighlighting, syntaxTree } from '@codemirror/language';
export { closeBrackets, closeBracketsKeymap } from '@codemirror/autocomplete';
export { closeSearchPanel, findNext, findPrevious, openSearchPanel, replaceAll, replaceNext, search, searchKeymap, SearchQuery, setSearchQuery } from '@codemirror/search';
export { deleteMarkupBackward, insertNewlineContinueMarkupCommand, markdownLanguage } from '@codemirror/lang-markdown';
export { tagHighlighter, tags } from '@lezer/highlight';
