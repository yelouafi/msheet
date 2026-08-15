interface ConditionalFormatValidationErrorProps {
  id: string;
  invalid: boolean;
  message: string;
}

export function ConditionalFormatValidationError({
  id,
  invalid,
  message,
}: ConditionalFormatValidationErrorProps) {
  if (!invalid) return null;

  return (
    <span id={id} className="mt-1 block text-[12px] text-red-600">
      {message}
    </span>
  );
}
