// Check the JXA protocol without Office. A live Word session is a separate test.
const { readFileSync } = require("node:fs");
const { runInNewContext } = require("node:vm");
const assert = require("node:assert/strict");
const source = "/Users/example/Reports/图 1 (draft's copy).docx";
const output = "/private/tmp/FullRes-Test/word.pdf";
const doc = {
    fullName() { return source; },
    saved() { return true; },
    saveAs(options) {
        assert.equal(options.fileName, output);
        assert.equal(options.fileFormat, "format PDF");
        saves++;
    }
};
let saves = 0;
const word = { running: () => true, documents: [doc], activeDocument: () => doc };
const context = { Application: (id) => { assert.equal(id, "com.microsoft.Word"); return word; } };
runInNewContext(readFileSync("macos/Word.js", "utf-8"), context);
assert.equal(JSON.parse(context.run(["inspect"])).source, source);
assert.throws(() => context.run(["export", "another.docx", output]), /FULLRES_CHANGED/);
assert.throws(() => context.run(["export", source, source]), /FULLRES_CHANGED/);
assert.equal(JSON.parse(context.run(["export", source, output])).source, source);
doc.saved = () => false;
assert.throws(() => context.run(["inspect"]), /FULLRES_UNSAVED/);
doc.saved = () => true;
doc.fullName = () => "https://example.org/test.docx";
assert.throws(() => context.run(["inspect"]), /FULLRES_LOCAL/);
word.documents = [];
assert.throws(() => context.run(["inspect"]), /FULLRES_NO_DOC/);
assert.equal(saves, 1);
console.log("Word adapter mock checks passed");
