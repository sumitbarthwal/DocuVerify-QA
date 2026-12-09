import { QAIssue, ReportStats, RuleConfig } from '../types';
import { runFullDocumentQA } from './qaEngine';
import type { QAWorkerRequest, QAWorkerResponse } from '../workers/qaWorker';

let workerInstance: Worker | null = null;
let latestRequestId = 0;

interface PendingJob {
  resolve: (result: { issues: QAIssue[]; stats: ReportStats }) => void;
  reject: (err: Error) => void;
  cancelled: boolean;
}

const pendingJobs = new Map<number, PendingJob>();

function getQAWorker(): Worker | null {
  if (typeof window === 'undefined' || typeof Worker === 'undefined') {
    return null;
  }
  if (!workerInstance) {
    try {
      workerInstance = new Worker(new URL('../workers/qaWorker.ts', import.meta.url), {
        type: 'module',
      });
      workerInstance.onmessage = (event: MessageEvent<QAWorkerResponse>) => {
        const msg = event.data;
        if (!msg) return;
        const job = pendingJobs.get(msg.requestId);
        if (!job) return;
        pendingJobs.delete(msg.requestId);

        if (job.cancelled || msg.requestId < latestRequestId) {
          // Stale scan superseded by newer document edit
          return;
        }

        if (msg.type === 'QA_RESULT' && msg.issues && msg.stats) {
          job.resolve({ issues: msg.issues, stats: msg.stats });
        } else {
          job.reject(new Error(msg.error || 'Worker QA failed'));
        }
      };
      workerInstance.onerror = (err) => {
        console.warn('QA Worker error, falling back gracefully:', err);
        workerInstance = null;
        for (const [id, job] of pendingJobs.entries()) {
          if (!job.cancelled) {
            job.reject(new Error('QA Worker crashed'));
          }
          pendingJobs.delete(id);
        }
      };
    } catch (err) {
      console.warn('Could not initialize QA Web Worker:', err);
      workerInstance = null;
    }
  }
  return workerInstance;
}

/**
 * Runs full deterministic QA off the main UI thread.
 * Automatically supersedes earlier in-flight requests when newer edits arrive.
 */
export function runQAInBackground(
  text: string,
  config: RuleConfig
): {
  requestId: number;
  promise: Promise<{ issues: QAIssue[]; stats: ReportStats } | null>;
  cancel: () => void;
} {
  latestRequestId += 1;
  const requestId = latestRequestId;

  // Mark previous pending jobs as cancelled so stale payloads never commit
  for (const [id, job] of pendingJobs.entries()) {
    if (id < requestId) {
      job.cancelled = true;
      job.resolve = () => {};
    }
  }

  const worker = getQAWorker();
  if (!worker) {
    const promise = new Promise<{ issues: QAIssue[]; stats: ReportStats } | null>((resolve) => {
      setTimeout(() => {
        if (requestId < latestRequestId) {
          resolve(null);
          return;
        }
        resolve(runFullDocumentQA(text, config));
      }, 0);
    });
    return {
      requestId,
      promise,
      cancel: () => {
        // Handled via latestRequestId comparison
      },
    };
  }

  let localCancelled = false;
  const promise = new Promise<{ issues: QAIssue[]; stats: ReportStats } | null>((resolve, reject) => {
    pendingJobs.set(requestId, {
      resolve: (res) => {
        if (localCancelled || requestId < latestRequestId) {
          resolve(null);
        } else {
          resolve(res);
        }
      },
      reject: (err) => {
        if (localCancelled || requestId < latestRequestId) {
          resolve(null);
        } else {
          // Graceful fallback to synchronous QA if worker fails unexpectedly
          try {
            resolve(runFullDocumentQA(text, config));
          } catch {
            reject(err);
          }
        }
      },
      cancelled: false,
    });

    const request: QAWorkerRequest = {
      type: 'RUN_QA',
      requestId,
      text,
      config,
    };
    worker.postMessage(request);
  });

  return {
    requestId,
    promise,
    cancel: () => {
      localCancelled = true;
      const job = pendingJobs.get(requestId);
      if (job) {
        job.cancelled = true;
      }
    },
  };
}
