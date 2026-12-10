// DSH Host-owned directory; never infer workspace membership from a path.
export async function readDeepseekCatalog(ctx, signal) {
  const registry = ctx?.workspaceRegistry;
  const controller = ctx?.sessionController;
  if (!registry || !controller || typeof registry.list !== 'function' || typeof controller.list !== 'function') {
    throw { code: 'DEEPSEEK_CATALOG_UNAVAILABLE', status: 503, message: 'DSH 工作区或会话目录服务不可用。' };
  }
  const workspaces = registry.list();
  const { items } = await controller.list({}, signal || new AbortController().signal);
  const sessions = new Map(items.map(item => [String(item.sessionId), item]));
  const archived = new Set((registry.archivedSessionIds || []).map(String));
  const projects = [];
  const threads = [];
  for (const workspace of workspaces) {
    const projectId = String(workspace.id);
    const path = String(workspace.path);
    const projectName = String(workspace.title);
    projects.push({ projectId, projectName, label: projectName, projectPath: path, path });
    for (const id of workspace.sessionIds) {
      const threadId = String(id);
      const item = sessions.get(threadId);
      if (!item || archived.has(threadId) || item.origin === 'subagent' || item.parentSessionId || item.blank) continue;
      // DSH titleProjectionDefinition wire view is string | null, not a snapshot object.
      const projectedTitle = item.projections?.values?.title;
      const title = typeof projectedTitle === 'string' && projectedTitle.trim() ? projectedTitle : threadId;
      threads.push({ threadId, id: threadId, title, threadTitle: title, projectId, projectName, projectPath: path, cwd: path, updatedAt: item.updatedAt });
    }
  }
  return { projects, threads, updatedAt: new Date().toISOString(), source: 'dsh-workspace-registry + session-controller' };
}
