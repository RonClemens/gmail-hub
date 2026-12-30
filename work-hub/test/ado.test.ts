import assert from "node:assert/strict";
import { AdoClient } from "../src/ado.js";
import { fakeFetch } from "./fake.js";

const coll = "https://ado.example.local/tfs/DefaultCollection";
const wi = (id: number, title: string, state = "Active") => ({
  id,
  fields: { "System.Title": title, "System.WorkItemType": "Task", "System.State": state, "System.AssignedTo": { displayName: "Ron" }, "System.TeamProject": "Proj A", "System.ChangedDate": "2026-12-30T12:00:00Z" },
});
const { f, calls } = fakeFetch((c) => {
  const u = new URL(c.url);
  const p = decodeURIComponent(u.pathname);
  if (p.endsWith("/_apis/wit/wiql")) return { json: { workItems: [{ id: 7 }, { id: 3 }] } };
  if (p.endsWith("/_apis/wit/workitems") && c.method === "GET") return { json: { value: [wi(3, "Three"), null, wi(7, "Seven")] } };
  if (p.endsWith("/_apis/connectionData")) return { json: { authenticatedUser: { id: "me-guid", providerDisplayName: "Ron" } } };
  if (p.endsWith("/_apis/projects")) return { json: { value: [{ name: "Proj A" }, { name: "Locked" }] } };
  if (p.includes("/Locked/")) return { status: 403, json: { message: "TF401019: no access" } };
  if (p.endsWith("/_apis/git/pullrequests")) {
    return {
      json: {
        value: [
          { pullRequestId: 12, title: "Add parser", repository: { name: "tools" }, createdBy: { displayName: "Pat" }, creationDate: "2026-12-29T10:00:00Z", sourceRefName: "refs/heads/feature/x", targetRefName: "refs/heads/main", reviewers: [{ id: "me-guid", displayName: "Ron", vote: 0, isRequired: true }, { id: "o", displayName: "Lee", vote: 10 }] },
        ],
      },
    };
  }
  if (p.endsWith("/_apis/wit/workitems/7") && c.method === "PATCH") return { json: wi(7, "Seven", "Closed") };
  if (p.endsWith("/_apis/wit/workitems/9")) return { text: "<html>sign in</html>", status: 200 };
  return { status: 404, json: { message: `unexpected ${c.method} ${p}` } };
});
const ado = new AdoClient({ collectionUrl: `${coll}/`, pat: "secret-pat", apiVersion: "6.0", doneStates: ["Closed", "Won't Fix"], fetch: f });

const items = await ado.myWork(10);
assert.deepEqual(items.map((i) => [i.id, i.title]), [[7, "Seven"], [3, "Three"]], "keeps WIQL order, skips missing items");
assert.equal(items[0].link, `${coll}/Proj%20A/_workitems/edit/7`);
const wiql = JSON.parse(calls[0].body!).query as string;
assert.match(wiql, /\[System\.AssignedTo\] = @Me AND \[System\.State\] NOT IN \('Closed', 'Won''t Fix'\)/);
assert.equal(calls[0].headers.Authorization, `Basic ${Buffer.from(":secret-pat").toString("base64")}`);
assert.match(calls[0].url, /api-version=6\.0/);
assert.match(calls[1].url, /ids=7,3&fields=System\.Id,/);

const changed = await ado.changedSince(1.5);
assert.equal(changed.length, 2);
assert.match(JSON.parse(calls[2].body!).query, /@Today - 1 ORDER BY/);

const prs = await ado.pullRequests("reviewer");
assert.equal(prs.pullRequests.length, 1);
assert.deepEqual(
  { myVote: prs.pullRequests[0].myVote, source: prs.pullRequests[0].sourceBranch, link: prs.pullRequests[0].link, lee: prs.pullRequests[0].reviewers[1].vote },
  { myVote: "no vote", source: "feature/x", link: `${coll}/Proj%20A/_git/tools/pullrequest/12`, lee: "approved" },
);
assert.match(prs.errors[0].error, /TF401019/);
const prCall = calls.find((c) => c.url.includes("/Proj%20A/_apis/git/pullrequests"))!;
assert.match(prCall.url, /searchCriteria\.reviewerId=me-guid/);
assert.ok(!calls.find((c) => c.url.includes("connectionData"))!.url.includes("api-version"), "connectionData is called without api-version");

calls.length = 0;
await ado.updateWorkItem(7, { state: "Closed", fields: { "Microsoft.VSTS.Scheduling.RemainingWork": 0 } });
assert.equal(calls[0].headers["Content-Type"], "application/json-patch+json");
assert.deepEqual(JSON.parse(calls[0].body!), [
  { op: "add", path: "/fields/System.State", value: "Closed" },
  { op: "add", path: "/fields/Microsoft.VSTS.Scheduling.RemainingWork", value: 0 },
]);
await assert.rejects(() => ado.updateWorkItem(7, { fields: { "../x": "y" } }), /Not a field reference name/);
await assert.rejects(() => ado.updateWorkItem(7, {}), /Nothing to change/);
await assert.rejects(() => ado.getWorkItem(9, false), /answered with a page/);
console.log("ado ok");
