const fs = require("node:fs");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const load = name => fs.readFileSync("build/tests/" + name + ".js", "utf8");
const inspect = load("inspect");
const submit = load("submit");
class Field {
    constructor(type) { this.type = type; this.events = []; }
    getClientRects() { return [1]; }
    set value(v) { this.text = v; }
    get value() { return this.text; }
    dispatchEvent(e) { this.events.push(e.type); }
}
const user = new Field("text"), pass = new Field("password");
const button = new Field("button");
button.innerText = "登 录";
let clicks = 0;
button.click = () => clicks++;
const origin = "https://portal.nwafu.edu.cn";
const context = {
    HTMLInputElement: Field, Event, URL,
    location: {origin, href: origin + "/login"},
    getComputedStyle: () => ({visibility: "visible"}),
    document: {
        body: {innerText: ""},
        querySelectorAll: sel => sel.startsWith("input:") ? [user, pass] : [button],
    }
};
const run = (code, expected) => assert.equal(vm.runInNewContext(code, context), expected);
run(inspect, "ready");
assert.equal(clicks,0);
run(submit,"submitted");
assert.equal(user.value,"sample");
assert.equal(pass.value,"A'\"中文\\!");
assert.deepEqual(pass.events,["input","change","blur"]);
button.innerText = "注销";
run(submit,"online");
context.document.body.innerText = "通知 已经在线了 确认";
run(inspect,"busy");
run(submit,"busy");
button.innerText = "登录";
context.document.body.innerText = "账号或密码有误";
run(submit,"rejected");
context.document.body.innerText = "";
context.location.origin = "https://example.org";
run(submit,"blocked");
context.location.origin = origin;
user.form = {hasAttribute: () => true, action: "https://example.org"};
run(submit,"blocked");
user.form = null;
pass.getClientRects = () => [];
run(submit,"waiting");
assert.equal(clicks, 1);
console.log("PASS simulated DOM: login, encoding, online, rejection, origin, form action, missing field");
