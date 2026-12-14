import { base64, type Plugin } from "openagentd";
import { makeTools } from "./_tools.ts";

// Jobs run straight through, with no pause. Pausing with sleep() resets the runtime's 5 s clock, but a few calls
// that slept never got a reply, which is worse than a clear error. The largest documented input takes about 2 s.
export default { tools: makeTools(base64.decode) } satisfies Plugin;
