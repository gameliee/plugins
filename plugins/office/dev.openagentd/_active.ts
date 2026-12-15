// A fill copies every part it does not change into the new file. Parts that act when the file is opened (an
// embedded object, a template or file loaded from elsewhere, a link that runs a program) would go along, so
// a template that has one is refused. Reading such a file is safe, and the read tools do not call this.
import { shown } from "./_names.ts";
import { decode, parse } from "./_xml.ts";

const SAFE_SCHEMES = new Set(["http", "https", "mailto"]);
// The last part of a relationship type: .../relationships/oleObject, .../package, and so on.
const ACTIVE_TYPES = new Set(["oleobject", "package", "attachedtemplate", "frame", "subdocument", "externallink"]);
const PROGRAM_ACTION = /^ppaction:\/\/(program|macro|hlinkfile)/i;

const localName = (name: string) => name.slice(name.lastIndexOf(":") + 1);

// A chart keeps its data in an embedded .xlsx that PowerPoint and Word open only for "Edit Data". That
// workbook, linked from a chart's own relationships, is allowed; any other embedded part is refused.
const CHART_RELS = /^(.*\/)?charts\/_rels\/[^/]+\.xml\.rels$/i;

function resolve(relsPath: string, target: string): string {
  const base = target.startsWith("/") ? [] : relsPath.replace(/_rels\/[^/]+$/, "").split("/").filter(Boolean);
  for (const step of target.split("/")) {
    if (step === "..") base.pop();
    else if (step && step !== ".") base.push(step);
  }
  return base.join("/");
}

function chartWorkbooks(parts: Map<string, Uint8Array>): Set<string> {
  const allowed = new Set<string>();
  for (const [path, data] of parts) {
    if (!CHART_RELS.test(path)) continue;
    parse(decode(data), {
      open(name, attrs) {
        if (localName(name) !== "Relationship") return;
        const target = (attrs.Target ?? "").trim();
        if ((attrs.Type ?? "").toLowerCase().endsWith("/package") && (attrs.TargetMode ?? "").trim().toLowerCase() !== "external" && /\.xlsx$/i.test(target) && !/^[a-z][a-z0-9+.-]*:/i.test(target)) {
          allowed.add(resolve(path, target).toLowerCase());
        }
      },
    });
  }
  return allowed;
}

export function refuseActive(parts: Map<string, Uint8Array>, app: "Word" | "PowerPoint"): void {
  const refuse = (found: string, path: string): never => {
    throw new Error(`This template has ${found} (${shown(path)}). A fill copies it into the new file unchanged, so it is refused. Remove it in ${app}, save a copy and try again.`);
  };
  const workbooks = chartWorkbooks(parts);
  for (const [path, data] of parts) {
    if (/(^|\/)embeddings\//i.test(path) && !workbooks.has(path.toLowerCase())) refuse("an embedded object or file", path);
    if (/\.rels$/i.test(path)) {
      const chart = CHART_RELS.test(path);
      parse(decode(data), {
        open(name, attrs) {
          if (localName(name) !== "Relationship") return;
          const type = (attrs.Type ?? "").toLowerCase();
          const kind = type.slice(type.lastIndexOf("/") + 1);
          const chartData = chart && kind === "package" && workbooks.has(resolve(path, (attrs.Target ?? "").trim()).toLowerCase());
          if (ACTIVE_TYPES.has(kind) && !chartData) refuse("an embedded object, linked object or attached template", path);
          const scheme = /^([a-z][a-z0-9+.-]*):/i.exec((attrs.Target ?? "").trim())?.[1].toLowerCase();
          const external = (attrs.TargetMode ?? "").trim().toLowerCase() === "external";
          const safe = scheme !== undefined && SAFE_SCHEMES.has(scheme);
          // Outside the file, only a link to a web or mail address is kept.
          if (external ? !(type.endsWith("/hyperlink") && safe) : scheme !== undefined && !safe) refuse("a link to a file or address outside the document", path);
        },
      });
    } else if (app === "PowerPoint" && /^ppt\/.*\.xml$/i.test(path)) {
      const xml = decode(data);
      if (/ppaction:/i.test(xml)) {
        parse(xml, {
          open(_, attrs) {
            if (attrs.action !== undefined && PROGRAM_ACTION.test(attrs.action.trim())) refuse("a link that runs a program or macro", path);
          },
        });
      }
    }
  }
}
