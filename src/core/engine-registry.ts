import { ENGINE_KINDS, type EngineKind, type EngineOpenMeta, type EngineSession } from './engine-session';
import { OoxmlEngineSession } from './ooxml-engine-session';
import { FolioEngineSession } from './folio-engine-session';

export const DEFAULT_ENGINE: EngineKind = 'folio';

/** `LEXDOCX_ENGINE` picks the engine (`folio` by default since R5; `ooxml` stays selectable by the flag). */
export function engineFromEnvironment(value: string | undefined = process.env.LEXDOCX_ENGINE): EngineKind {
  const wanted = value?.trim();
  if (!wanted) return DEFAULT_ENGINE;
  if ((ENGINE_KINDS as readonly string[]).includes(wanted)) return wanted as EngineKind;
  throw new Error(`Nieznany silnik „${wanted}” w LEXDOCX_ENGINE. Dostępne: ${ENGINE_KINDS.join(', ')}.`);
}

export async function openEngineSession(kind: EngineKind, bytes: Uint8Array, meta: EngineOpenMeta): Promise<EngineSession> {
  switch (kind) {
    case 'ooxml':
      return OoxmlEngineSession.open(bytes, meta);
    case 'folio':
      return FolioEngineSession.open(bytes, meta);
  }
}
