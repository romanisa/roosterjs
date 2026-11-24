// Extracts string-literal `html`/`rawHtml` properties from RoosterJS paste e2e test files.
const ts = require('../../roosterjs/node_modules/typescript');
const fs = require('fs');
const path = require('path');
const R = path.join(__dirname, '../../roosterjs/packages/roosterjs-content-model-plugins/test/paste/e2e');
const files = ['htmlTemplates/wordClipboardContent.ts', 'cmPasteFromWordTest.ts', 'cmPasteFromWacTest.ts'];
function evalStr(n) {
  if (ts.isStringLiteral(n) || ts.isNoSubstitutionTemplateLiteral(n)) return n.text;
  if (ts.isBinaryExpression(n) && n.operatorToken.kind === ts.SyntaxKind.PlusToken) {
    const a = evalStr(n.left), b = evalStr(n.right); return a != null && b != null ? a + b : null;
  }
  if (ts.isParenthesizedExpression(n)) return evalStr(n.expression);
  return null;
}
const out = [];
for (const f of files) {
  const src = ts.createSourceFile(f, fs.readFileSync(path.join(R, f), 'utf8'), ts.ScriptTarget.Latest, true);
  const visit = (n, ctx) => {
    if (ts.isVariableDeclaration(n) && n.name.getText) ctx = n.name.getText();
    if (ts.isCallExpression(n) && n.expression.getText() === 'it' && n.arguments[0]) ctx = evalStr(n.arguments[0]) || ctx;
    if (ts.isPropertyAssignment(n) || ts.isBinaryExpression(n) && n.operatorToken.kind === ts.SyntaxKind.EqualsToken) {
      const name = ts.isPropertyAssignment(n) ? n.name.getText() : n.left.getText().split('.').pop();
      const init = ts.isPropertyAssignment(n) ? n.initializer : n.right;
      if (name === 'html' || name === 'rawHtml') {
        const v = evalStr(init);
        if (v && v.length > 200) out.push({ file: f, ctx, prop: name, html: v });
      }
    }
    ts.forEachChild(n, c => visit(c, ctx));
  };
  visit(src, '');
}
fs.writeFileSync(path.join(__dirname, '../fixtures/real/rooster-tests.json'), JSON.stringify(out, null, 1));
out.forEach(o => console.log(o.file, '|', o.ctx, '|', o.prop, o.html.length, /ProgId content=Word|xmlns:w=/.test(o.html) ? 'WORD-DESKTOP' : /OutlineElement|WACImage|ListContainerWrapper/.test(o.html) ? 'WAC' : ''));
