/* global Office */
(function () {
  "use strict";

  const WEB_COMPOSE_URL = "https://outlook.office.com/calendar/deeplink/compose";
  const MAX_FORM_BODY_CHARS = 32000;
  const MAX_WEB_URL_CHARS = 8000;
  const NOTIFICATION_KEY = "oneWeekFollowUp";
  // The old Teams join link is removed so the follow-up doesn't send people to last week's Teams meeting.
  const REMOVE_OLD_TEAMS_LINK = true;

  const TEAMS_LINK = /teams\.(microsoft|live)\.com/i;
  const TEAMS_TEXT_BLOCK = /_{40,}[^\S\n]*\r?\n\s*Microsoft Teams[\s\S]*?_{40,}/gi;
  const SEPARATOR_TEXT = /^\s*_{40,}\s*$/;

  function addOneWeek(date) {
    const next = new Date(date.getTime());
    next.setDate(next.getDate() + 7); // calendar days, so the wall-clock time survives DST changes
    return next;
  }

  function getAsync(property, ...args) {
    return new Promise((resolve, reject) => {
      property.getAsync(...args, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value);
        } else {
          reject(result.error || new Error("Outlook couldn't read the meeting."));
        }
      });
    });
  }

  function isReadMode(item) {
    return typeof item.start.getAsync !== "function";
  }

  function supports(version) {
    return Office.context.requirements.isSetSupported("Mailbox", version);
  }

  async function getBody(item, coercionType) {
    try {
      return (await getAsync(item.body, coercionType)) || "";
    } catch (e) {
      return "";
    }
  }

  async function getRooms(item) {
    if (!item.enhancedLocation || !supports("1.8")) return [];
    try {
      const locations = (await getAsync(item.enhancedLocation)) || [];
      return locations.filter(
        (l) => l.emailAddress && l.locationIdentifier && l.locationIdentifier.type === Office.MailboxEnums.LocationType.Room
      );
    } catch (e) {
      return [];
    }
  }

  // A series (not a single occurrence) has a recurrence pattern but no parent seriesId.
  async function isSeriesMaster(item, readMode) {
    if (!item.recurrence || !supports("1.7")) return false;
    const recurrence = readMode ? item.recurrence : await getAsync(item.recurrence).catch(() => null);
    return !!recurrence && (item.seriesId === null || item.seriesId === "");
  }

  async function readMeeting(item) {
    const readMode = isReadMode(item);
    const [html, text, rooms, seriesMaster] = await Promise.all([
      getBody(item, Office.CoercionType.Html),
      getBody(item, Office.CoercionType.Text),
      getRooms(item),
      isSeriesMaster(item, readMode),
    ]);
    const meeting = { readMode, html, text, rooms, seriesMaster };

    if (readMode) {
      return Object.assign(meeting, {
        subject: item.subject || "",
        start: item.start,
        end: item.end,
        location: item.location || "",
        organizer: item.organizer,
        required: item.requiredAttendees || [],
        optional: item.optionalAttendees || [],
      });
    }

    const [subject, start, end, location, required, optional] = await Promise.all([
      getAsync(item.subject),
      getAsync(item.start),
      getAsync(item.end),
      getAsync(item.location),
      getAsync(item.requiredAttendees),
      getAsync(item.optionalAttendees),
    ]);
    return Object.assign(meeting, {
      subject: subject || "",
      start,
      end,
      location: location || "",
      organizer: null,
      required: required || [],
      optional: optional || [],
    });
  }

  function escapeHtml(text) {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function textToHtml(text) {
    return escapeHtml(text).replace(/\r?\n/g, "<br>");
  }

  function stripTeamsFromText(text) {
    let removedTeams = false;
    const cleaned = text.replace(TEAMS_TEXT_BLOCK, (block) => {
      if (!TEAMS_LINK.test(block)) return block;
      removedTeams = true;
      return "";
    });
    return { text: cleaned.trim(), removedTeams };
  }

  // Teams invites wrap their join info between two long "_____" lines; remove that whole section.
  function stripTeamsFromHtml(html) {
    const doc = new DOMParser().parseFromString(html, "text/html");
    const separators = [];
    const walker = doc.createTreeWalker(doc.body, 0x4 /* NodeFilter.SHOW_TEXT */);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (SEPARATOR_TEXT.test(node.nodeValue)) separators.push(node);
    }

    let removedTeams = false;
    for (let i = 0; i < separators.length - 1; i++) {
      const range = doc.createRange();
      range.setStartBefore(separators[i]);
      range.setEndAfter(separators[i + 1]);
      const section = range.cloneContents();
      const hasTeamsLink = Array.from(section.querySelectorAll("a[href]")).some((a) =>
        TEAMS_LINK.test(a.getAttribute("href"))
      );
      if (/Microsoft Teams/i.test(range.toString()) && hasTeamsLink) {
        range.deleteContents();
        removedTeams = true;
        i++;
      }
    }
    return Object.assign(htmlParts(doc), { removedTeams });
  }

  function htmlParts(doc) {
    const styles = Array.from(doc.querySelectorAll("style"))
      .map((s) => s.outerHTML)
      .join("");
    const body = doc.body.innerHTML.trim();
    return { html: body, styledHtml: body ? styles + body : "" };
  }

  function prepareBody(rawHtml, rawText) {
    if (!REMOVE_OLD_TEAMS_LINK) {
      const parts = rawHtml ? htmlParts(new DOMParser().parseFromString(rawHtml, "text/html")) : {};
      return { html: parts.html || "", styledHtml: parts.styledHtml || "", text: rawText || "", removedTeams: false };
    }
    const text = stripTeamsFromText(rawText || "");
    const html = rawHtml ? stripTeamsFromHtml(rawHtml) : { html: "", styledHtml: "", removedTeams: false };
    // If only the plain-text copy had a recognizable Teams block, don't risk sending the HTML with the old link.
    const useHtml = !(text.removedTeams && !html.removedTeams);
    return {
      html: useHtml ? html.html : "",
      styledHtml: useHtml ? html.styledHtml : "",
      text: text.text,
      removedTeams: html.removedTeams || text.removedTeams,
    };
  }

  function emailsFrom(list, seen) {
    const emails = [];
    for (const entry of list || []) {
      const email = entry && (entry.emailAddress || "").trim();
      if (!email) continue;
      const key = email.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
      emails.push(email);
    }
    return emails;
  }

  function buildFollowUp(meeting, selfEmail) {
    const seen = new Set([(selfEmail || "").toLowerCase()]);
    const required = emailsFrom([meeting.organizer].concat(meeting.required), seen);
    const optional = emailsFrom(meeting.optional, seen);
    const resources = emailsFrom(meeting.rooms, seen);
    const body = prepareBody(meeting.html, meeting.text);

    return {
      subject: meeting.subject,
      location: meeting.location,
      start: addOneWeek(meeting.start),
      end: addOneWeek(meeting.end),
      required,
      optional,
      resources,
      body,
      removedTeams: body.removedTeams,
    };
  }

  function fitText(text, maxLength, measure) {
    if (measure(text) <= maxLength) return text;
    let cut = text.length;
    while (cut > 0 && measure(text.slice(0, cut) + "\n…") > maxLength) {
      cut = Math.floor(cut * 0.9);
    }
    return cut > 0 ? text.slice(0, cut) + "\n…" : "";
  }

  function bodyForForm(body) {
    if (body.styledHtml && body.styledHtml.length <= MAX_FORM_BODY_CHARS) return body.styledHtml;
    if (body.html && body.html.length <= MAX_FORM_BODY_CHARS) return body.html;
    return textToHtml(fitText(body.text || "", MAX_FORM_BODY_CHARS, (t) => textToHtml(t).length));
  }

  function toUtcString(date) {
    return date.toISOString().replace(/\.\d{3}Z$/, "Z");
  }

  function buildWebComposeUrl(followUp) {
    const params = [
      ["path", "/calendar/action/compose"],
      ["rru", "addevent"],
      ["subject", followUp.subject],
      ["startdt", toUtcString(followUp.start)],
      ["enddt", toUtcString(followUp.end)],
    ];
    if (followUp.location) params.push(["location", followUp.location]);
    const to = followUp.required.concat(followUp.resources);
    if (to.length) params.push(["to", to.join(",")]);
    if (followUp.optional.length) params.push(["cc", followUp.optional.join(",")]);
    if (followUp.removedTeams) params.push(["online", "1"]);

    const base =
      WEB_COMPOSE_URL +
      "?" +
      params.map(([k, v]) => k + "=" + (k === "path" ? v : encodeURIComponent(v))).join("&");
    const budget = MAX_WEB_URL_CHARS - base.length - "&body=".length;
    const encodedLength = (s) => encodeURIComponent(s).length;
    const { styledHtml, html, text } = followUp.body;

    let body = "";
    if (styledHtml && encodedLength(styledHtml) <= budget) body = styledHtml;
    else if (html && encodedLength(html) <= budget) body = html;
    else if (text) body = textToHtml(fitText(text, budget, (t) => encodedLength(textToHtml(t))));

    return body ? base + "&body=" + encodeURIComponent(body) : base;
  }

  function openInBrowser(url) {
    if (
      Office.context.ui &&
      typeof Office.context.ui.openBrowserWindow === "function" &&
      Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1")
    ) {
      Office.context.ui.openBrowserWindow(url);
      return true;
    }
    return !!window.open(url, "_blank");
  }

  function formatWhen(date) {
    return date.toLocaleString("en-US", {
      weekday: "short",
      month: "short",
      day: "numeric",
      hour: "numeric",
      minute: "2-digit",
    });
  }

  function notify(item, type, message) {
    return new Promise((resolve) => {
      if (!item || !item.notificationMessages) return resolve();
      const details = { type, message: message.slice(0, 150) };
      if (type === Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage) {
        details.icon = "Icon.16x16";
        details.persistent = false;
      }
      try {
        item.notificationMessages.replaceAsync(NOTIFICATION_KEY, details, () => resolve());
      } catch (e) {
        resolve();
      }
    });
  }

  async function scheduleOneWeekFollowUp(event) {
    const mailbox = Office.context.mailbox;
    const item = mailbox.item;
    try {
      const meeting = await readMeeting(item);
      if (meeting.seriesMaster) {
        throw new Error("This is the whole series. Open a single occurrence, then try again.");
      }

      const followUp = buildFollowUp(meeting, mailbox.userProfile.emailAddress);
      let message;
      if (meeting.readMode) {
        mailbox.displayNewAppointmentForm({
          subject: followUp.subject,
          start: followUp.start,
          end: followUp.end,
          location: followUp.location,
          requiredAttendees: followUp.required,
          optionalAttendees: followUp.optional,
          resources: followUp.resources,
          body: bodyForForm(followUp.body),
        });
        message = "Follow-up for " + formatWhen(followUp.start) + " is open. Review it and click Send.";
        if (followUp.removedTeams) message += " Turn on Teams meeting if it's off.";
      } else {
        // Outlook doesn't allow opening a new appointment form while editing a meeting, so use Outlook on the web.
        if (!openInBrowser(buildWebComposeUrl(followUp))) {
          throw new Error("The browser window was blocked. Allow pop-ups for Outlook and try again.");
        }
        message = "Follow-up for " + formatWhen(followUp.start) + " opened in your browser. Review it and click Send.";
      }
      await notify(item, Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage, message);
    } catch (error) {
      const reason = (error && error.message) || String(error);
      await notify(item, Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage, "Couldn't schedule follow-up: " + reason);
    } finally {
      event.completed();
    }
  }

  globalThis.scheduleOneWeekFollowUp = scheduleOneWeekFollowUp;
  globalThis.OneWeekFollowUp = {
    addOneWeek,
    buildFollowUp,
    buildWebComposeUrl,
    bodyForForm,
    prepareBody,
    stripTeamsFromText,
    stripTeamsFromHtml,
  };

  Office.onReady(() => {
    if (Office.actions && typeof Office.actions.associate === "function") {
      Office.actions.associate("scheduleOneWeekFollowUp", scheduleOneWeekFollowUp);
    }
  });
})();
