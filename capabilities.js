// Candidate host capability contract: only the current exact add-in build is eligible.
export const INCREMENTAL_CLIENT_BUILD = "20270101-incremental.6";
export const INCREMENTAL_TOOLS = Object.freeze(["et.write_blocks","excel.write_blocks","wpp.replace_text_batch","word.replace_text_batch","wpp.insert_text","word.insert_text"]);
export function incrementalCapabilities(session, pump = null) {
  const host = String(session?.host || "").split(".")[0].toLowerCase();
  const known = ["et","excel","wpp","word"].includes(host);
  const supported = known && session?.clientBuild === INCREMENTAL_CLIENT_BUILD && session?.commandProtocol === "execution-id-v1";
  const ready = supported && session.status === "online" && (pump===null||pump.active===true);
  return { clientVersion: session?.clientVersion || null, clientBuild: session?.clientBuild || null, toolPrefix: known ? `connector_suite_${host}_` : null, incrementalReady: ready,
    requiredClientBuild: INCREMENTAL_CLIENT_BUILD, commandProtocol:session?.commandProtocol||null, commandPumpState:pump?.state||null, incrementalSupported:supported, incrementalTools: supported ? INCREMENTAL_TOOLS.filter(x=>x.startsWith(host+".")).map(x=>"connector_suite_"+x.replace(".","_")) : [],
    incrementalStatus: ready ? "ready" : !known ? "unknown_host" : session?.status !== "online" ? "offline" : !supported ? "reload_required" : "channel_not_ready" };
}
