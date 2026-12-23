// Compiles the bundled program to the JavaScript Acrobat understands (ES5). Acrobat has no
// JIT: every step is interpreted, so the usual output (iterators for every loop, checks in
// every constructor, property descriptors for every object spread) is several times slower
// than the same work written plainly. The assumptions below hold for index.html and this
// folder; test/parity.js checks the result against the website itself.

const babel = require("@babel/core");

const ASSUMPTIONS = {
  // Classes are only ever created with "new", and extend ordinary functions.
  noClassCalls: true, superIsCallableConstructor: true, constantSuper: true, noNewArrows: true,
  // No symbols, getters-with-side-effects or document.all in objects that are spread or read.
  setSpreadProperties: true, objectRestNoSymbols: true, setComputedProperties: true, noDocumentAll: true,
  // Template literals hold strings and numbers.
  ignoreToPrimitiveHint: true, ignoreFunctionLength: true
};

// for (const x of list) … becomes an index loop over toList(list), re-reading the length
// each time round, as an array's own iterator does.
function plainLoops({ types: t }) {
  return {
    visitor: {
      ForOfStatement(path) {
        const list = path.scope.generateUidIdentifier("list"), index = path.scope.generateUidIdentifier("at");
        const item = t.memberExpression(list, index, true);
        const left = path.node.left;
        const first = t.isVariableDeclaration(left) ? t.variableDeclaration(left.kind, [t.variableDeclarator(left.declarations[0].id, item)]) : t.expressionStatement(t.assignmentExpression("=", left, item));
        const body = t.isBlockStatement(path.node.body) ? path.node.body.body : [path.node.body];
        path.replaceWith(t.forStatement(
          t.variableDeclaration("let", [t.variableDeclarator(list, t.callExpression(t.identifier("BT_toList"), [path.node.right])), t.variableDeclarator(index, t.numericLiteral(0))]),
          t.binaryExpression("<", index, t.memberExpression(list, t.identifier("length"))),
          t.updateExpression("++", index),
          t.blockStatement([first].concat(body))
        ));
      }
    }
  };
}

// Babel's own helpers, with the array case (the only common one) first and cheap.
const HELPERS = {
  _toConsumableArray: "function _toConsumableArray(source) { return BT_spread(source); }",
  _slicedToArray: "function _slicedToArray(source) { return Array.isArray(source) ? source : BT_toList(source); }",
  _toArray: "function _toArray(source) { return Array.isArray(source) ? source : BT_toList(source); }",
  // async functions: as Babel has them, with this program's own Promise.
  asyncGeneratorStep: "function asyncGeneratorStep(run, resolve, reject, next, fail, step, input) { try { var result = run[step](input), value = result.value; } catch (error) { return void reject(error); } if (result.done) resolve(value); else BT_Promise.resolve(value).then(next, fail); }",
  _asyncToGenerator: "function _asyncToGenerator(body) { return function () { var self = this, args = arguments; return new BT_Promise(function (resolve, reject) { var run = body.apply(self, args); function next(value) { asyncGeneratorStep(run, resolve, reject, next, fail, 'next', value); } function fail(error) { asyncGeneratorStep(run, resolve, reject, next, fail, 'throw', error); } next(void 0); }); }; }"
};
const UNUSED = ["_arrayWithoutHoles", "_iterableToArray", "_unsupportedIterableToArray", "_nonIterableSpread", "_arrayLikeToArray", "_arrayWithHoles", "_iterableToArrayLimit", "_nonIterableRest"];
function plainHelpers({ template }) {
  return { visitor: { FunctionDeclaration(path) {
    const name = path.node.id && path.node.id.name;
    if (!name) return;
    if (Object.prototype.hasOwnProperty.call(HELPERS, name) && !path.node._plain) { const next = template.statement.ast(HELPERS[name]); next._plain = true; path.replaceWith(next); path.skip(); }
    else if (UNUSED.indexOf(name) >= 0) path.remove();
  } } };
}

function lowerToES5(code) {
  const options = { babelrc: false, configFile: false, sourceType: "script", compact: false, comments: false };
  const looped = babel.transformSync(code, Object.assign({ plugins: [plainLoops] }, options)).code;
  const lowered = babel.transformSync(looped, Object.assign({ assumptions: ASSUMPTIONS, presets: [["@babel/preset-env", { targets: { ie: "11" }, useBuiltIns: false, exclude: ["transform-typeof-symbol"] }]] }, options)).code;
  return babel.transformSync(lowered, Object.assign({ plugins: [plainHelpers] }, options)).code;
}

module.exports = { lowerToES5 };
