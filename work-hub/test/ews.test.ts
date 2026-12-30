import assert from "node:assert/strict";
import { EwsOutlook } from "../src/outlook/ews.js";
import { fakeFetch } from "./fake.js";

const wrap = (inner: string) =>
  `<?xml version="1.0" encoding="utf-8"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">${inner}</s:Body></s:Envelope>`;
const findMail = wrap(
  `<m:FindItemResponse><m:ResponseMessages><m:FindItemResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode><m:RootFolder TotalItemsInView="1" IncludesLastItemInRange="true"><t:Items>` +
    `<t:Message><t:ItemId Id="AAA=" ChangeKey="CK"/><t:Subject>Status &amp; plan</t:Subject><t:DateTimeReceived>2026-12-30T13:00:00Z</t:DateTimeReceived><t:IsRead>false</t:IsRead><t:Preview>see attached</t:Preview><t:ConversationId Id="CONV"/>` +
    `<t:From><t:Mailbox><t:Name>Pat Lee</t:Name><t:EmailAddress>pat@example.local</t:EmailAddress></t:Mailbox></t:From></t:Message>` +
    `</t:Items></m:RootFolder></m:FindItemResponseMessage></m:ResponseMessages></m:FindItemResponse>`,
);
const findCal = wrap(
  `<m:FindItemResponse><m:ResponseMessages><m:FindItemResponseMessage ResponseClass="Success"><m:RootFolder><t:Items>` +
    `<t:CalendarItem><t:ItemId Id="E1"/><t:Subject>Design review</t:Subject><t:Start>2026-12-30T15:00:00Z</t:Start><t:End>2026-12-30T16:00:00Z</t:End><t:IsAllDayEvent>false</t:IsAllDayEvent><t:Location>Room 2</t:Location><t:UID>u1</t:UID><t:LegacyFreeBusyStatus>Busy</t:LegacyFreeBusyStatus></t:CalendarItem>` +
    `<t:CalendarItem><t:ItemId Id="E2"/><t:Subject>Holiday</t:Subject><t:Start>2027-01-01T05:00:00Z</t:Start><t:End>2027-01-02T05:00:00Z</t:End><t:IsAllDayEvent>true</t:IsAllDayEvent></t:CalendarItem>` +
    `</t:Items></m:RootFolder></m:FindItemResponseMessage></m:ResponseMessages></m:FindItemResponse>`,
);
const err = wrap(
  `<m:GetItemResponse><m:ResponseMessages><m:GetItemResponseMessage ResponseClass="Error"><m:MessageText>The specified object was not found in the store.</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode></m:GetItemResponseMessage></m:ResponseMessages></m:GetItemResponse>`,
);
const created = wrap(
  `<m:CreateItemResponse><m:ResponseMessages><m:CreateItemResponseMessage ResponseClass="Success"><m:Items><t:CalendarItem><t:ItemId Id="NEW"/></t:CalendarItem></m:Items></m:CreateItemResponseMessage></m:ResponseMessages></m:CreateItemResponse>`,
);

const { f, calls } = fakeFetch((c) => {
  if (c.body!.includes("<m:CalendarView")) return { text: findCal };
  if (c.body!.includes("<m:FindItem")) return { text: findMail };
  if (c.body!.includes("<m:GetItem")) return { text: err };
  if (c.body!.includes("<m:CreateItem")) return { text: created };
  return { status: 500, text: "<x/>" };
});
const ews = new EwsOutlook({ url: "https://mail.example.local/EWS/Exchange.asmx", version: "Exchange2013_SP1", tz: "America/New_York", authHeader: async () => "Basic abc", fetch: f });

const m = await ews.unread(24, 25);
assert.deepEqual(m, [{ id: "AAA=", conversationId: "CONV", from: "Pat Lee <pat@example.local>", subject: "Status & plan", received: "2026-12-30T08:00:00-05:00", preview: "see attached", unread: true }]);
const req = calls[0].body!;
assert.match(req, /<t:RequestServerVersion Version="Exchange2013_SP1"\/>/);
assert.match(req, /FieldURI="message:IsRead"\/><t:FieldURIOrConstant><t:Constant Value="false"/);
assert.ok(req.indexOf("<m:Restriction>") < req.indexOf("<m:SortOrder>") && req.indexOf("<m:SortOrder>") < req.indexOf("<m:ParentFolderIds>"), "FindItem children in schema order");
assert.equal(calls[0].headers.Authorization, "Basic abc");

await ews.search(`budget <draft> & "Q1"`, 5);
assert.match(calls[1].body!, /<m:QueryString>budget &lt;draft&gt; &amp; &quot;Q1&quot;<\/m:QueryString>/);

const ag = await ews.agenda(new Date("2026-12-30T05:00:00Z"), new Date("2027-01-06T05:00:00Z"));
assert.deepEqual(ag.events.map((e) => [e.title, e.start, e.end, e.allDay, e.showAs]), [
  ["Design review", "2026-12-30T10:00:00-05:00", "2026-12-30T11:00:00-05:00", false, "Busy"],
  ["Holiday", "2027-01-01", "2027-01-02", true, undefined],
]);

await assert.rejects(() => ews.getMessage("nope"), /EWS GetItem: The specified object was not found/);

const r = await ews.createEvent({ title: "Focus <deep>", start: "2027-01-04", end: "2027-01-04" });
assert.equal(r.id, "NEW");
const body = calls.at(-1)!.body!;
assert.match(body, /SendMeetingInvitations="SendToNone"/);
assert.match(body, /<t:Subject>Focus &lt;deep&gt;<\/t:Subject>/);
assert.match(body, /<t:Start>2027-01-04T00:00:00-05:00<\/t:Start><t:End>2027-01-05T00:00:00-05:00<\/t:End><t:IsAllDayEvent>true/);
assert.doesNotMatch(body, /Attendees/);

// Exchange 2010 has no Preview property.
const old = new EwsOutlook({ url: "https://m/EWS/Exchange.asmx", version: "Exchange2010_SP2", tz: "UTC", authHeader: async () => "x", fetch: f });
await old.unread(1, 1);
assert.doesNotMatch(calls.at(-1)!.body!, /item:Preview/);

const { f: f401 } = fakeFetch(() => ({ status: 401, text: "" }));
const denied = new EwsOutlook({ url: "https://m/EWS/Exchange.asmx", version: "Exchange2016", tz: "UTC", authHeader: async () => "x", fetch: f401 });
await assert.rejects(() => denied.unread(1, 1), /OUTLOOK_PROVIDER=com/);
console.log("ews ok");
