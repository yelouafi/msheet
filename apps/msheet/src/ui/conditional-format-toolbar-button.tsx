import type { ReactNode } from "react";

export function FormatToolbarButton({
  title,
  active,
  onClick,
  children,
}: {
  title: string;
  active?: boolean;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={`flex h-[30px] w-[30px] items-center justify-center rounded-md border ${
        active
          ? "border-blue-500 bg-blue-50 text-blue-700"
          : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
      }`}
      onClick={onClick}
      aria-label={title}
      aria-pressed={!!active}
      title={title}
    >
      {children}
    </button>
  );
}
