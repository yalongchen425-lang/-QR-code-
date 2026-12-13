/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React from 'react';
import { AlertCircle, AlertTriangle, Check, FileSpreadsheet, X } from 'lucide-react';

export interface PendingMutation {
  type: 'append_rows' | 'create_spreadsheet';
  title: string;
  description: string;
  targetName: string;
  sheetTab?: string;
  targetRange?: string;
  itemsPreview?: string[];
  onConfirm: () => Promise<void>;
}

interface ConfirmMutationModalProps {
  mutation: PendingMutation | null;
  loading: boolean;
  error?: string;
  onCancel: () => void;
  onConfirm: () => void;
}

export const ConfirmMutationModal: React.FC<ConfirmMutationModalProps> = ({
  mutation,
  loading,
  error,
  onCancel,
  onConfirm,
}) => {
  if (!mutation) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-stone-950/55 backdrop-blur-xs p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-modal-title"
    >
      <div className="w-full max-w-md bg-white rounded-3xl border border-stone-200 shadow-2xl overflow-hidden animate-fade-in">
        <div className="p-6 space-y-4">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-center gap-3">
              <div className="w-11 h-11 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0">
                <FileSpreadsheet className="w-6 h-6" />
              </div>
              <div>
                <h3 id="confirm-modal-title" className="text-base font-extrabold text-stone-900">
                  {mutation.title}
                </h3>
                <p className="text-xs text-stone-500 mt-0.5">請確認 Google 試算表寫入位置與內容</p>
              </div>
            </div>
            <button
              type="button"
              onClick={onCancel}
              disabled={loading}
              className="p-1.5 rounded-xl text-stone-400 hover:text-stone-600 hover:bg-stone-100 transition-colors"
            >
              <X className="w-5 h-5" />
            </button>
          </div>

          <p className="text-sm text-stone-700 leading-relaxed">{mutation.description}</p>

          <div className="bg-stone-50 border border-stone-200/80 rounded-2xl p-3.5 space-y-2 text-xs">
            <div className="flex items-center justify-between gap-2">
              <span className="text-stone-500 font-medium shrink-0">目標試算表</span>
              <span className="font-bold text-stone-900 truncate">{mutation.targetName}</span>
            </div>
            {mutation.sheetTab && (
              <div className="flex items-center justify-between gap-2">
                <span className="text-stone-500 font-medium shrink-0">工作表分頁</span>
                <span className="font-bold text-indigo-700">{mutation.sheetTab}</span>
              </div>
            )}
            {mutation.targetRange && (
              <div className="flex items-center justify-between gap-2">
                <span className="text-stone-500 font-medium shrink-0">寫入儲存格</span>
                <span className="font-mono font-bold text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded-lg truncate">
                  {mutation.targetRange}
                </span>
              </div>
            )}
            {mutation.itemsPreview && mutation.itemsPreview.length > 0 && (
              <div className="pt-2 border-t border-stone-200/70 space-y-1">
                <span className="text-stone-500 font-medium block">將寫入的編號與姓名：</span>
                <ul className="space-y-1 max-h-32 overflow-y-auto">
                  {mutation.itemsPreview.map((item, i) => (
                    <li
                      key={i}
                      className="px-2.5 py-1.5 rounded-xl bg-white border border-stone-200/60 font-mono text-[11px] text-stone-800 truncate"
                    >
                      {item}
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>

          {error && (
            <div className="flex items-start gap-2 text-xs text-rose-800 bg-rose-50 border border-rose-200 rounded-xl px-3 py-2.5">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
              <span>{error}</span>
            </div>
          )}

          <div className="flex items-center gap-2 text-[11px] text-amber-800 bg-amber-50 border border-amber-200/70 rounded-xl px-3 py-2">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            <span>確認後將會直接更新您的 Google 雲端試算表資料。</span>
          </div>
        </div>

        <div className="bg-stone-50 px-6 py-4 flex items-center justify-end gap-2.5 border-t border-stone-200/70">
          <button
            type="button"
            onClick={onCancel}
            disabled={loading}
            className="px-4 py-2.5 rounded-2xl text-xs font-bold text-stone-600 hover:bg-stone-200/70 transition-colors disabled:opacity-50"
          >
            取消
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={loading}
            className="px-5 py-2.5 rounded-2xl text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white shadow-md shadow-indigo-600/25 flex items-center gap-1.5 transition-all disabled:opacity-60"
          >
            <Check className="w-4 h-4" />
            {loading ? '寫入中...' : '確認寫入'}
          </button>
        </div>
      </div>
    </div>
  );
};
