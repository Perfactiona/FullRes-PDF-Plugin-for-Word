// Automation is limited to the current, saved document. All paths arrive as
// arguments, including names containing quotes and non-ASCII characters.
function run(args) {
    const word = Application("com.microsoft.Word");
    if (!word.running()) throw new Error("FULLRES_NO_DOC");
    word.includeStandardAdditions = false;
    if (word.documents.length === 0) throw new Error("FULLRES_NO_DOC");
    const doc = word.activeDocument();
    function state(d) {
        if (!d.saved()) throw new Error("FULLRES_UNSAVED");
        const path = String(d.fullName());
        if (!/\.docx$/i.test(path) || /^https?:/i.test(path)) {
            throw new Error("FULLRES_LOCAL");
        }
        return path;
    }
    const source = state(doc);
    if (args[0] === "inspect") return JSON.stringify({source:source});
    if (args.length !== 3 || args[0] !== "export" || source !== args[1] ||
        !/^\/.+\/word\.pdf$/.test(args[2])) throw new Error("FULLRES_CHANGED");
    doc.saveAs({fileName:args[2], fileFormat:"format PDF"});
    if (state(word.activeDocument()) !== source) throw new Error("FULLRES_CHANGED");
    return JSON.stringify({source:source});
}
