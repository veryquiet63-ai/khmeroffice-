import { CheckCircle2, Download, Share, Smartphone, X } from 'lucide-react';

interface InstallModalProps {
  open: boolean;
  onClose: () => void;
  isInstallable: boolean;
  isInstalled: boolean;
  onInstall: () => Promise<boolean>;
}

export function InstallModal({ open, onClose, isInstallable, isInstalled, onInstall }: InstallModalProps) {
  if (!open) return null;

  return (
    <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4">
      <div className="w-full max-w-md bg-white dark:bg-[#1B1F27] border border-slate-200 dark:border-slate-700 rounded-xl shadow-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between">
          <div className="flex items-center gap-2 font-semibold text-sm text-slate-900 dark:text-slate-100">
            <Smartphone className="w-4 h-4 text-[#185ABD]" />
            <span>ដំឡើង ខ្មែរ Office 2026 លើទូរសព្ទ</span>
          </div>
          <button
            onClick={onClose}
            className="w-8 h-8 rounded-lg flex items-center justify-center text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
            aria-label="បិទ"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs leading-relaxed text-slate-600 dark:text-slate-300">
          {isInstalled ? (
            <div className="flex items-center gap-2.5 p-3 rounded-lg bg-emerald-50 dark:bg-emerald-950/40 text-emerald-800 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>កម្មវិធីនេះត្រូវបានដំឡើងនៅលើឧបករណ៍របស់អ្នករួចរាល់ហើយ។</span>
            </div>
          ) : isInstallable ? (
            <button
              onClick={async () => {
                const ok = await onInstall();
                if (ok) onClose();
              }}
              className="w-full py-2.5 px-4 rounded-lg bg-[#185ABD] hover:bg-[#10418A] text-white font-semibold text-sm flex items-center justify-center gap-2 transition-colors cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>ដំឡើងភ្លាមៗ (One-Click Install)</span>
            </button>
          ) : null}

          <div className="space-y-3 divide-y divide-slate-100 dark:divide-slate-800">
            <div className="pt-1">
              <p className="font-semibold text-slate-900 dark:text-slate-100 mb-1">Android (Chrome / Edge)</p>
              <p>
                ចុចសញ្ញាចុច ៣ <b>(⋮)</b> នៅជ្រុងខាងស្តាំលើ រួចជ្រើសយក <b>“ដំឡើងកម្មវិធី” (Install app / Add to Home screen)</b> ដើម្បីប្រើពេញអេក្រង់ដូចកម្មវិធី APK ផ្ទាល់ និងអាចប្រើបានពេលគ្មានអ៊ីនធឺណិត។
              </p>
            </div>

            <div className="pt-3">
              <p className="font-semibold text-slate-900 dark:text-slate-100 mb-1 flex items-center gap-1.5">
                <Share className="w-3.5 h-3.5 text-slate-500" />
                iPhone / iPad (Safari)
              </p>
              <p>
                ចុចប៊ូតុង <b>Share</b> នៅខាងក្រោម រួចអូសចុះជ្រើសយក <b>“Add to Home Screen”</b>។
              </p>
            </div>

            <div className="pt-3">
              <p className="font-semibold text-slate-900 dark:text-slate-100 mb-1">បង្កើតឯកសារ .APK ផ្ទាល់</p>
              <p>
                កម្មវិធីនេះត្រូវបានរៀបចំតាមស្តង់ដារ PWA ពេញលេញ (manifest, service worker និង icons 192px/512px)។ អ្នកអាចយកតំណ URL នៃកម្មវិធីបន្ទាប់ពី Publish ទៅបង្កើតជាឯកសារ <b>.APK / .AAB</b> បានយ៉ាងងាយតាម <b>PWABuilder.com</b>។
              </p>
            </div>
          </div>

          <button
            onClick={onClose}
            className="w-full py-2.5 rounded-lg border border-slate-300 dark:border-slate-600 text-slate-800 dark:text-slate-200 font-medium text-xs hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors cursor-pointer"
          >
            បិទ
          </button>
        </div>
      </div>
    </div>
  );
}
