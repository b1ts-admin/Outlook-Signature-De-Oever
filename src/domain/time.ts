import { AddinError } from './errors.ts';

export async function within<T>(work: Promise<T>, ms: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      work,
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(new AddinError('timeout')), ms);
      }),
    ]);
  } finally {
    clearTimeout(timer);
  }
}
