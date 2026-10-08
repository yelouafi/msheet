import type { ReactNode } from "react";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function InspectorPanelHeaderView({
  displayLanguage,
  actions,
  onClose,
  onCollapse,
  status,
  subtitle,
  title,
}: {
  displayLanguage?: DisplayLanguageSetting;
  actions?: ReactNode;
  onClose?: () => void;
  onCollapse: () => void;
  status?: ReactNode;
  subtitle?: ReactNode;
  title: ReactNode;
}) {
  const { t } = getUiStrings(displayLanguage);
  return (
    <div className="flex min-h-[48px] shrink-0 items-start gap-2 border-b border-gray-200 bg-white px-3 py-2.5">
      <div className="min-w-0 flex-1">
        <h2 className="truncate text-[15px] font-semibold text-gray-900">{title}</h2>
        {subtitle ? <p className="mt-0.5 truncate text-[11px] text-gray-500">{subtitle}</p> : null}
        {status ? <div className="mt-0.5 min-h-4 text-[10px] font-medium text-blue-700">{status}</div> : null}
      </div>
      {actions ? <div className="relative flex shrink-0 items-center gap-1">{actions}</div> : null}
      <button
        type="button"
        className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-[15px] text-gray-500 hover:bg-gray-100 hover:text-gray-900"
        aria-label={t("inspector.collapse")}
        title={t("inspector.collapse")}
        onClick={onCollapse}
      >
        ›
      </button>
      {onClose ? (
        <button
          type="button"
          className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-[17px] text-gray-500 hover:bg-gray-100 hover:text-gray-900"
          aria-label={t("inspector.close")}
          title={t("inspector.close")}
          onClick={onClose}
        >
          ×
        </button>
      ) : null}
    </div>
  );
}

export function InspectorTabs({
  active,
  onChange,
  tabs,
}: {
  active: string;
  onChange: (id: string) => void;
  tabs: readonly { id: string; label: string }[];
}) {
  return (
    <div className="grid shrink-0 grid-cols-2 border-b border-gray-200 bg-gray-50 px-3 pt-2" role="tablist">
      {tabs.map((tab) => (
        <button
          key={tab.id}
          type="button"
          role="tab"
          data-inspector-tab={tab.id}
          aria-selected={active === tab.id}
          className={`border-b-2 px-3 py-2 text-[12px] font-medium ${
            active === tab.id
              ? "border-blue-600 text-blue-700"
              : "border-transparent text-gray-600 hover:text-gray-900"
          }`}
          onClick={() => onChange(tab.id)}
        >
          {tab.label}
        </button>
      ))}
    </div>
  );
}

export function InspectorSection({
  children,
  className = "",
  title,
}: {
  children: ReactNode;
  className?: string;
  title?: ReactNode;
}) {
  return (
    <section className={`rounded-lg border border-gray-200 bg-white ${className}`}>
      {title ? (
        <h3 className="border-b border-gray-100 px-3 py-2 text-[11px] font-semibold uppercase tracking-wide text-gray-500">
          {title}
        </h3>
      ) : null}
      <div className="p-3">{children}</div>
    </section>
  );
}
