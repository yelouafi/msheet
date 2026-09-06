export interface CommandRejection {
  readonly status: "rejected";
  readonly code: string;
  readonly message: string;
}
