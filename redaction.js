"use strict";
/* global Word */
var __awaiter = (this && this.__awaiter) || function (thisArg, _arguments, P, generator) {
    function adopt(value) { return value instanceof P ? value : new P(function (resolve) { resolve(value); }); }
    return new (P || (P = Promise))(function (resolve, reject) {
        function fulfilled(value) { try { step(generator.next(value)); } catch (e) { reject(e); } }
        function rejected(value) { try { step(generator["throw"](value)); } catch (e) { reject(e); } }
        function step(result) { result.done ? resolve(result.value) : adopt(result.value).then(fulfilled, rejected); }
        step((generator = generator.apply(thisArg, _arguments || [])).next());
    });
};
var __generator = (this && this.__generator) || function (thisArg, body) {
    var _ = { label: 0, sent: function() { if (t[0] & 1) throw t[1]; return t[1]; }, trys: [], ops: [] }, f, y, t, g = Object.create((typeof Iterator === "function" ? Iterator : Object).prototype);
    return g.next = verb(0), g["throw"] = verb(1), g["return"] = verb(2), typeof Symbol === "function" && (g[Symbol.iterator] = function() { return this; }), g;
    function verb(n) { return function (v) { return step([n, v]); }; }
    function step(op) {
        if (f) throw new TypeError("Generator is already executing.");
        while (g && (g = 0, op[0] && (_ = 0)), _) try {
            if (f = 1, y && (t = op[0] & 2 ? y["return"] : op[0] ? y["throw"] || ((t = y["return"]) && t.call(y), 0) : y.next) && !(t = t.call(y, op[1])).done) return t;
            if (y = 0, t) op = [op[0] & 2, t.value];
            switch (op[0]) {
                case 0: case 1: t = op; break;
                case 4: _.label++; return { value: op[1], done: false };
                case 5: _.label++; y = op[1]; op = [0]; continue;
                case 7: op = _.ops.pop(); _.trys.pop(); continue;
                default:
                    if (!(t = _.trys, t = t.length > 0 && t[t.length - 1]) && (op[0] === 6 || op[0] === 2)) { _ = 0; continue; }
                    if (op[0] === 3 && (!t || (op[1] > t[0] && op[1] < t[3]))) { _.label = op[1]; break; }
                    if (op[0] === 6 && _.label < t[1]) { _.label = t[1]; t = op; break; }
                    if (t && _.label < t[2]) { _.label = t[2]; _.ops.push(op); break; }
                    if (t[2]) _.ops.pop();
                    _.trys.pop(); continue;
            }
            op = body.call(thisArg, _);
        } catch (e) { op = [6, e]; y = 0; } finally { f = t = 0; }
        if (op[0] & 5) throw op[1]; return { value: op[0] ? op[1] : void 0, done: true };
    }
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.redactDocument = redactDocument;
function redactDocument() {
    return __awaiter(this, void 0, void 0, function () {
        var _this = this;
        return __generator(this, function (_a) {
            switch (_a.label) {
                case 0: return [4 /*yield*/, Word.run(function (context) { return __awaiter(_this, void 0, void 0, function () {
                        var doc, section, header, body, patterns, _loop_1, _i, patterns_1, _a, regex, label;
                        return __generator(this, function (_b) {
                            switch (_b.label) {
                                case 0:
                                    doc = context.document;
                                    // Enable Track Changes (Word API 1.5)
                                    if (typeof doc.trackRevisions === "boolean") {
                                        doc.trackRevisions = true;
                                    }
                                    section = context.document.sections.getFirst();
                                    header = section.getHeader("Primary");
                                    header.insertParagraph("CONFIDENTIAL DOCUMENT", Word.InsertLocation.start);
                                    body = context.document.body;
                                    patterns = [
                                        { regex: /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/i, label: "[REDACTED EMAIL]" },
                                        { regex: /\b\d{3}-\d{2}-\d{4}\b/, label: "[REDACTED SSN]" },
                                        { regex: /\b(\+?\d{1,2}[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{4}\b/, label: "[REDACTED PHONE]" }
                                    ];
                                    _loop_1 = function (regex, label) {
                                        var results;
                                        return __generator(this, function (_c) {
                                            switch (_c.label) {
                                                case 0:
                                                    results = body.search(regex.source, { matchCase: false });
                                                    results.load("items");
                                                    return [4 /*yield*/, context.sync()];
                                                case 1:
                                                    _c.sent();
                                                    results.items.forEach(function (range) {
                                                        range.insertText(label, Word.InsertLocation.replace);
                                                    });
                                                    return [2 /*return*/];
                                            }
                                        });
                                    };
                                    _i = 0, patterns_1 = patterns;
                                    _b.label = 1;
                                case 1:
                                    if (!(_i < patterns_1.length)) return [3 /*break*/, 4];
                                    _a = patterns_1[_i], regex = _a.regex, label = _a.label;
                                    return [5 /*yield**/, _loop_1(regex, label)];
                                case 2:
                                    _b.sent();
                                    _b.label = 3;
                                case 3:
                                    _i++;
                                    return [3 /*break*/, 1];
                                case 4: return [4 /*yield*/, context.sync()];
                                case 5:
                                    _b.sent();
                                    return [2 /*return*/];
                            }
                        });
                    }); })];
                case 1:
                    _a.sent();
                    return [2 /*return*/];
            }
        });
    });
}
//# sourceMappingURL=redaction.js.map