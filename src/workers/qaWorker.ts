import { RuleConfig } from '../types';
import { runFullDocumentQA } from '../services/qaEngine';

export interface QAWorkerRequest {
  type: 'RUN_QA';
  requestId: number;
  text: string;
  config: RuleConfig;
}

export interface QAWorkerResponse {
  type: 'QA_RESULT' | 'QA_ERROR';
  requestId: number;
  issues?: ReturnType<typeof runFullDocumentQA>['issues'];
  stats?: ReturnType<typeof runFullDocumentQA>['stats'];
  error?: string;
}

self.onmessage = (event: MessageEvent<QAWorkerRequest>) => {
  const payload = event.data;
  if (!payload || payload.type !== 'RUN_QA') return;

  try {
    const result = runFullDocumentQA(payload.text, payload.config);
    const response: QAWorkerResponse = {
      type: 'QA_RESULT',
      requestId: payload.requestId,
      issues: result.issues,
      stats: result.stats,
    };
    self.postMessage(response);
  } catch (err: any) {
    const response: QAWorkerResponse = {
      type: 'QA_ERROR',
      requestId: payload.requestId,
      error: err?.message || 'Background QA execution error',
    };
    self.postMessage(response);
  }
};
