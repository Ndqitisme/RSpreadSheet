// Internal ambient declaration for optional `vue` peer dependency during typecheck.
// Never published into `dist/*.d.ts`.
declare module 'vue' {
  export function h(
    type: string | object,
    props?: Record<string, unknown> | null,
    children?: unknown,
  ): unknown;
  export function defineComponent<T extends object>(
    options: T,
  ): T & (new () => import('./vue-core.js').Vue3ViewerPublicInstance);
}
