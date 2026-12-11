import React, { useEffect, useState } from 'react';
import { getAuditSnapshot, PrivacyAuditSnapshot, subscribeAudit } from '../utils/privacyAudit';

export const PrivacyAuditBadge: React.FC = () => {
  const [snapshot, setSnapshot] = useState<PrivacyAuditSnapshot>(() => getAuditSnapshot());
  const [expanded, setExpanded] = useState(false);

  useEffect(() => {
    return subscribeAudit(setSnapshot);
  }, []);

  return (
    <div className="fixed bottom-3 right-3 z-50 font-mono text-xs">
      {expanded ? (
        <div className="w-80 rounded-lg border border-emerald-500/40 bg-slate-950/95 p-3 text-slate-100 shadow-xl backdrop-blur">
          <div className="mb-2 flex items-center justify-between">
            <span className="font-semibold text-emerald-400">Local Processing Inspector</span>
            <button
              type="button"
              onClick={() => setExpanded(false)}
              className="rounded px-1.5 py-0.5 text-slate-400 hover:bg-slate-800 hover:text-white"
            >
              Close
            </button>
          </div>
          <div className="space-y-1.5 text-[11px] leading-relaxed">
            <div>
              <span className="text-slate-400">Active Network Requests: </span>
              <span className="font-semibold text-emerald-400">{snapshot.activeNetworkRequests}</span>
            </div>
            <div>
              <span className="text-slate-400">Blocked Outgoing Calls: </span>
              <span className={snapshot.blockedRequests.length > 0 ? 'font-semibold text-amber-400' : 'text-emerald-400'}>
                {snapshot.blockedRequests.length}
              </span>
            </div>
            <div>
              <span className="text-slate-400">Processing Mode: </span>
              <span className="text-slate-200">{snapshot.processingMode}</span>
            </div>
            <div>
              <span className="text-slate-400">File Storage: </span>
              <span className="text-slate-200">{snapshot.fileStorage}</span>
            </div>
          </div>
        </div>
      ) : (
        <button
          type="button"
          onClick={() => setExpanded(true)}
          className="flex items-center gap-2 rounded-full border border-emerald-500/40 bg-slate-950/90 px-3 py-1.5 text-emerald-400 shadow-lg backdrop-blur hover:bg-slate-900"
          title="Open Local Processing Inspector"
        >
          <span className="h-2 w-2 rounded-full bg-emerald-400" />
          <span>Offline: {snapshot.activeNetworkRequests} reqs</span>
        </button>
      )}
    </div>
  );
};
