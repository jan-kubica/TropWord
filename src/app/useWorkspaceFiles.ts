import { useCallback, useState } from 'react';
import type { RedlineFileSummary, WorkspaceFileSummary } from '../core/types';
import { hubClient } from '../api/hub-client';

/** Workspace directory + file lists (documents and redline files) and the refresh used after every disk-changing action. */
export function useWorkspaceFiles() {
  const [workspaceDir, setWorkspaceDir] = useState('');
  const [workspaceFiles, setWorkspaceFiles] = useState<WorkspaceFileSummary[]>([]);
  const [redlineFiles, setRedlineFiles] = useState<RedlineFileSummary[]>([]);
  const [sentFiles, setSentFiles] = useState<WorkspaceFileSummary[]>([]);

  const refreshWorkspaceList = useCallback(async () => {
    try {
      const ws = await hubClient.listWorkspaceFiles();
      setWorkspaceFiles(ws.files);
      setRedlineFiles(ws.redlineFiles ?? []);
      setSentFiles(ws.sentFiles ?? []);
      setWorkspaceDir(ws.workspaceDir);
    } catch {
      // Ignore transient refresh error
    }
  }, []);

  return { workspaceDir, setWorkspaceDir, workspaceFiles, setWorkspaceFiles, redlineFiles, setRedlineFiles, sentFiles, setSentFiles, refreshWorkspaceList };
}
