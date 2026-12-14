import { base64, type Plugin } from "openagentd";
import { makeTools } from "./_tools.ts";

export default { tools: makeTools(base64.decode) } satisfies Plugin;
