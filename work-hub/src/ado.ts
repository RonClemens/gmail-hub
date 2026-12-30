import { type Fetch, HttpError, request } from "./util.js";

const FIELDS = [
  "System.Id",
  "System.Title",
  "System.WorkItemType",
  "System.State",
  "System.AssignedTo",
  "System.ChangedDate",
  "System.TeamProject",
  "System.AreaPath",
  "System.IterationPath",
  "Microsoft.VSTS.Common.Priority",
];
const VOTES: Record<string, string> = { "10": "approved", "5": "approved with suggestions", "0": "no vote", "-5": "waiting for author", "-10": "rejected" };
const q = encodeURIComponent;
const wiqlString = (s: string) => `'${s.replace(/'/g, "''")}'`;

export type AdoOptions = {
  collectionUrl: string; // e.g. https://ado.example.local/tfs/DefaultCollection
  pat: string;
  apiVersion: string; // 6.0 for Azure DevOps Server 2020, 7.0 or 7.1 for 2022
  doneStates: string[];
  projects?: string[];
  fetch?: Fetch;
};

export type WorkItem = {
  id: number;
  title: string;
  type: string;
  state: string;
  assignedTo?: string;
  changed?: string;
  project?: string;
  areaPath?: string;
  iterationPath?: string;
  priority?: number;
  link: string;
};

/** Azure DevOps Server (on-premises) REST client, signed in with a personal access token. */
export class AdoClient {
  private readonly f: Fetch;
  private readonly base: string;
  private meCache?: { id: string; name: string };
  constructor(private readonly o: AdoOptions) {
    this.f = o.fetch ?? fetch;
    this.base = o.collectionUrl.replace(/\/+$/, "");
  }

  private async call(path: string, init: { method?: string; body?: unknown; contentType?: string; noVersion?: boolean } = {}): Promise<any> {
    let url = `${this.base}/${path.replace(/^\//, "")}`;
    if (!init.noVersion && !/[?&]api-version=/.test(url)) url += `${url.includes("?") ? "&" : "?"}api-version=${q(this.o.apiVersion)}`;
    const r = await request(this.f, url, {
      method: init.method ?? "GET",
      headers: {
        Authorization: `Basic ${Buffer.from(`:${this.o.pat}`).toString("base64")}`,
        Accept: "application/json",
        ...(init.body !== undefined ? { "Content-Type": init.contentType ?? "application/json" } : {}),
      },
      body: init.body !== undefined ? JSON.stringify(init.body) : undefined,
      redirect: "manual", // a sign-in redirect means the PAT wasn't accepted
    });
    if (r.status >= 300 && r.status < 400) throw new HttpError("Azure DevOps redirected to a sign-in page: the personal access token wasn't accepted.", r.status);
    const text = await r.text();
    let j: any = {};
    try {
      j = text ? JSON.parse(text) : {};
    } catch {
      if (!r.ok) throw new HttpError(`Azure DevOps ${r.status}: ${r.statusText || "request failed"}`, r.status);
      throw new HttpError("Azure DevOps answered with a page, not data. Check ADO_COLLECTION_URL points at the collection.", r.status);
    }
    if (r.status === 401) throw new HttpError("Azure DevOps 401: the personal access token is missing, expired or lacks the scope.", 401);
    if (!r.ok) throw new HttpError(`Azure DevOps ${r.status}: ${j?.message ?? "request failed"}`, r.status);
    return j;
  }

  private link(project: string | undefined, id: number) {
    return `${this.base}/${q(project ?? "")}/_workitems/edit/${id}`;
  }

  private item(w: any): WorkItem {
    const f = w.fields ?? {};
    const who = f["System.AssignedTo"];
    return {
      id: w.id,
      title: f["System.Title"] ?? "",
      type: f["System.WorkItemType"] ?? "",
      state: f["System.State"] ?? "",
      assignedTo: typeof who === "object" ? who?.displayName : who,
      changed: f["System.ChangedDate"],
      project: f["System.TeamProject"],
      areaPath: f["System.AreaPath"],
      iterationPath: f["System.IterationPath"],
      priority: f["Microsoft.VSTS.Common.Priority"],
      link: this.link(f["System.TeamProject"], w.id),
    };
  }

  async me() {
    if (this.meCache) return this.meCache;
    const j = await this.call("_apis/connectionData?connectOptions=none&lastChangeId=-1&lastChangeId64=-1", { noVersion: true });
    const u = j.authenticatedUser ?? {};
    this.meCache = { id: u.id, name: u.providerDisplayName ?? u.customDisplayName ?? "" };
    return this.meCache;
  }

  /** Run a WIQL query and return work items with the standard fields. */
  async wiql(query: string, top = 50, project?: string): Promise<WorkItem[]> {
    const j = await this.call(`${project ? `${q(project)}/` : ""}_apis/wit/wiql?$top=${top}`, { method: "POST", body: { query } });
    const ids: number[] = (j.workItems ?? []).map((w: any) => w.id).slice(0, top);
    return this.byIds(ids);
  }

  async byIds(ids: number[]): Promise<WorkItem[]> {
    const out: WorkItem[] = [];
    for (let i = 0; i < ids.length; i += 200) {
      const chunk = ids.slice(i, i + 200);
      const j = await this.call(`_apis/wit/workitems?ids=${chunk.join(",")}&fields=${FIELDS.join(",")}&errorPolicy=omit`);
      out.push(...(j.value ?? []).filter(Boolean).map((w: any) => this.item(w)));
    }
    const order = new Map(ids.map((id, i) => [id, i]));
    return out.sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0));
  }

  private notDone() {
    return this.o.doneStates.length ? ` AND [System.State] NOT IN (${this.o.doneStates.map(wiqlString).join(", ")})` : "";
  }

  /** Open work items assigned to you, most recently changed first. */
  myWork(top = 50) {
    return this.wiql(
      `SELECT [System.Id] FROM WorkItems WHERE [System.AssignedTo] = @Me${this.notDone()} ORDER BY [System.ChangedDate] DESC`,
      top,
    );
  }

  /** Work items assigned to you that changed in the last N days (WIQL dates are whole days). */
  changedSince(days: number, top = 50) {
    return this.wiql(
      `SELECT [System.Id] FROM WorkItems WHERE [System.AssignedTo] = @Me AND [System.ChangedDate] >= @Today - ${Math.max(0, Math.floor(days))} ORDER BY [System.ChangedDate] DESC`,
      top,
    );
  }

  async getWorkItem(id: number, withComments = true) {
    const w = await this.call(`_apis/wit/workitems/${id}?$expand=relations`);
    const f = w.fields ?? {};
    const base = this.item(w);
    const description = String(f["System.Description"] ?? f["Microsoft.VSTS.TCM.ReproSteps"] ?? "");
    const relations = (w.relations ?? []).map((r: any) => ({ rel: r.attributes?.name ?? r.rel, url: r.url }));
    let comments: { by?: string; at?: string; text: string }[] | undefined;
    let commentsError: string | undefined;
    if (withComments && base.project) {
      try {
        // The comments API is still "preview" on Server 2020/2022.
        const c = await this.call(`${q(base.project)}/_apis/wit/workItems/${id}/comments?api-version=${q(this.o.apiVersion)}-preview.3&$top=50`);
        comments = (c.comments ?? []).map((x: any) => ({ by: x.createdBy?.displayName, at: x.createdDate, text: x.text ?? "" }));
      } catch (e) {
        commentsError = e instanceof Error ? e.message : String(e);
      }
    }
    return { ...base, description, acceptanceCriteria: f["Microsoft.VSTS.Common.AcceptanceCriteria"], tags: f["System.Tags"], relations, comments, commentsError };
  }

  async projects(): Promise<string[]> {
    if (this.o.projects?.length) return this.o.projects;
    const j = await this.call("_apis/projects?$top=200&stateFilter=wellFormed");
    return (j.value ?? []).map((p: any) => p.name);
  }

  private pr(p: any, project: string, myId?: string) {
    const repo = p.repository?.name ?? "";
    const mine = (p.reviewers ?? []).find((r: any) => r.id === myId);
    return {
      project,
      repository: repo,
      id: p.pullRequestId,
      title: p.title ?? "",
      createdBy: p.createdBy?.displayName,
      created: p.creationDate,
      sourceBranch: String(p.sourceRefName ?? "").replace(/^refs\/heads\//, ""),
      targetBranch: String(p.targetRefName ?? "").replace(/^refs\/heads\//, ""),
      isDraft: !!p.isDraft,
      status: p.status,
      myVote: mine ? (VOTES[String(mine.vote)] ?? String(mine.vote)) : undefined,
      reviewers: (p.reviewers ?? []).map((r: any) => ({ name: r.displayName, vote: VOTES[String(r.vote)] ?? String(r.vote), required: !!r.isRequired })),
      link: `${this.base}/${q(project)}/_git/${q(repo)}/pullrequest/${p.pullRequestId}`,
    };
  }

  /** Active pull requests where you are a reviewer (or the author), across projects. */
  async pullRequests(role: "reviewer" | "author", status = "active", top = 50) {
    const me = await this.me();
    const crit = role === "reviewer" ? `searchCriteria.reviewerId=${q(me.id)}` : `searchCriteria.creatorId=${q(me.id)}`;
    const projects = await this.projects();
    const errors: { source: string; error: string }[] = [];
    const lists = await Promise.all(
      projects.map(async (p) => {
        try {
          const j = await this.call(`${q(p)}/_apis/git/pullrequests?${crit}&searchCriteria.status=${q(status)}&$top=${top}`);
          return (j.value ?? []).map((x: any) => this.pr(x, p, me.id));
        } catch (e) {
          errors.push({ source: `pull requests in ${p}`, error: e instanceof Error ? e.message : String(e) });
          return [];
        }
      }),
    );
    const prs = lists.flat().sort((a, b) => String(b.created).localeCompare(String(a.created)));
    return { pullRequests: prs, errors };
  }

  async getPullRequest(project: string, repository: string, id: number) {
    const me = await this.me().catch(() => undefined);
    const p = await this.call(`${q(project)}/_apis/git/repositories/${q(repository)}/pullrequests/${id}`);
    return { ...this.pr(p, project, me?.id), description: p.description ?? "", mergeStatus: p.mergeStatus };
  }

  /** Adds a discussion entry through System.History, which every Server version supports. */
  async addComment(id: number, text: string) {
    const w = await this.call(`_apis/wit/workitems/${id}`, {
      method: "PATCH",
      contentType: "application/json-patch+json",
      body: [{ op: "add", path: "/fields/System.History", value: text }],
    });
    return this.item(w);
  }

  async updateWorkItem(id: number, changes: { state?: string; assignedTo?: string; fields?: Record<string, string | number> }) {
    const ops: { op: "add"; path: string; value: string | number }[] = [];
    if (changes.state) ops.push({ op: "add", path: "/fields/System.State", value: changes.state });
    if (changes.assignedTo !== undefined) ops.push({ op: "add", path: "/fields/System.AssignedTo", value: changes.assignedTo });
    for (const [k, v] of Object.entries(changes.fields ?? {})) {
      if (!/^[A-Za-z][\w.]*$/.test(k)) throw new Error(`Not a field reference name: ${k}`);
      ops.push({ op: "add", path: `/fields/${k}`, value: v });
    }
    if (!ops.length) throw new Error("Nothing to change");
    const w = await this.call(`_apis/wit/workitems/${id}`, { method: "PATCH", contentType: "application/json-patch+json", body: ops });
    return this.item(w);
  }
}
