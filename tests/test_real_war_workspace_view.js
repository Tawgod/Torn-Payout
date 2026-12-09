"use strict";
const assert=require("node:assert/strict");
const {renderRealWarWorkspace}=require("../railway-api/realWarWorkspaceView");
const fixture={"tab":"dashboard","visible":["dashboard","payouts","history","<script>"],"report":{"opponent":"<script>alert(1)</script>","status":"provisional","completeness":"partial","freshness":"fresh","revision":"r1"},"summary":{"payoutPool":500,"totalHits":5},"members":[{"name":"A&B","estimatedPayout":500,"warHits":5,"chainHits":0}]};
const html=renderRealWarWorkspace(fixture);
assert.ok(!html.includes("<script>"));assert.ok(html.includes("&lt;script&gt;"));assert.ok(html.includes("A&amp;B"));assert.ok(!html.includes("Final payouts"));assert.ok(html.includes('aria-current="page"'));assert.ok(html.includes("provisional"));
console.log("6 renderer assertions passed");
