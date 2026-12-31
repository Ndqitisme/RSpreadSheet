/** Loads `extras.ts` the first time something in it is needed. Licensed under MIT OR Apache-2.0. */

import type { FeatureHost } from './features/feature.js';

export type Extras = typeof import('./extras.js');

let load: () => Promise<Extras> = () => import('./extras.js');
let loaded: Extras | undefined;

/** For a page without a bundler: says where the file with the extras is. */
export function setExtrasLoader(loader: () => Promise<Extras>): void {
  load = loader;
  loaded = undefined;
}

/** A failed load is tried again the next time. */
export async function loadExtras(): Promise<Extras> {
  return (loaded ??= await load());
}

export type CollabModule = Pick<typeof import('@rspreadsheet/collab'), 'LanCollabClient'>;

let importCollab: () => Promise<CollabModule> = () => import('@rspreadsheet/collab');

/** For a page without a bundler: says where the file with the LAN collaboration client is. */
export function setCollabLoader(loader: () => Promise<CollabModule>): void {
  importCollab = loader;
}

export const loadCollab = (): Promise<CollabModule> => importCollab();

export const loadedExtras = (): Extras | undefined => loaded;

/**
 * Runs `use` with the extras, at once when they are here; tells the user when they cannot be loaded.
 * Escape while they load calls a command off, unless it is `kept`.
 */
export function withExtras(host: Pick<FeatureHost, 'say' | 'notify'>, use: (extras: Extras) => void, kept = false): void {
  if (loaded) {
    use(loaded);
    return;
  }
  const page = kept ? undefined : globalThis.document;
  let calledOff = false;
  const onKey = (e: KeyboardEvent): void => {
    if (e.key === 'Escape') calledOff = true;
  };
  page?.addEventListener('keydown', onKey, true);
  const failed = (): void =>
    host.notify(
      host.say({
        vi: 'Không tải được lệnh này. Kiểm tra kết nối mạng, sau đó chạy lại lệnh.',
        en: 'This command could not be loaded. Check the network connection, then run it again.',
        zh: '无法加载此命令。请检查网络连接，然后重新执行该命令。',
      }),
    );
  void loadExtras().then(
    (extras) => {
      page?.removeEventListener('keydown', onKey, true);
      if (!calledOff) use(extras);
    },
    () => {
      page?.removeEventListener('keydown', onKey, true);
      if (!calledOff) failed();
    },
  );
}
