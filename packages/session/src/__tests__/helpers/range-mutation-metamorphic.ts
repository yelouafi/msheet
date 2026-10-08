import type {CellCommentThread} from "@msheet/core/types";

export const RANGE_MUTATION_CASE_SEEDS = [
  0x1357_9bdf,
  0x2468_ace0,
  0x5eed_c11f,
  0xc0ff_ee11,
  0xdead_beef,
] as const;

export const RANGE_MUTATION_THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }, {
    id: "22222222-2222-4222-8222-222222222222",
    displayName: "Lin",
  }],
  comments: [{
    id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z",
    text: "Ask Lin",
    mentions: [{
      id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
      personId: "22222222-2222-4222-8222-222222222222",
      startIndex: 4,
      length: 3,
    }],
  }, {
    id: "cccccccc-cccc-4ccc-8ccc-cccccccccccc",
    parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "22222222-2222-4222-8222-222222222222",
    createdAt: "2026-08-21T10:05:00.000Z",
    text: "Reviewed",
    done: true,
  }],
};

export class ReplayableRangeMutationCase {
  private state: number;

  constructor(readonly seed: number) {
    this.state = seed >>> 0;
  }

  boolean(probability = 0.5): boolean {
    return this.next() < probability;
  }

  integer(min: number, max: number): number {
    return min + Math.floor(this.next() * (max - min + 1));
  }

  pick<T>(values: readonly T[]): T {
    return values[this.integer(0, values.length - 1)]!;
  }

  private next(): number {
    this.state = (Math.imul(this.state, 1_664_525) + 1_013_904_223) >>> 0;
    return this.state / 0x1_0000_0000;
  }
}

export function seedLabel(seed: number): string {
  return `seed=0x${seed.toString(16).padStart(8, "0")}`;
}
