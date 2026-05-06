interface SettingsSelectOption<T extends string = string> {
  value: T;
  label: string;
}

interface SettingsSelectFieldProps<T extends string> {
  label: string;
  value: T;
  options: readonly SettingsSelectOption<T>[];
  onChange: (value: T) => void;
}

export function SettingsSelectField<T extends string>({
  label,
  value,
  options,
  onChange,
}: SettingsSelectFieldProps<T>) {
  return (
    <label className="block">
      <span className="mb-1 block text-[13px] font-medium text-gray-700">{label}</span>
      <select
        className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
        value={value}
        onChange={(event) => onChange(event.target.value as T)}
      >
        {options.map((option) => (
          <option key={option.value || "auto"} value={option.value}>
            {option.label}
          </option>
        ))}
      </select>
    </label>
  );
}

interface SettingsTextFieldProps {
  label: string;
  value: string;
  placeholder?: string;
  onChange: (value: string) => void;
}

export function SettingsTextField({
  label,
  value,
  placeholder,
  onChange,
}: SettingsTextFieldProps) {
  return (
    <label className="block">
      <span className="mb-1 block text-[13px] font-medium text-gray-700">{label}</span>
      <input
        type="text"
        className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
        value={value}
        placeholder={placeholder}
        onChange={(event) => onChange(event.target.value)}
      />
    </label>
  );
}
