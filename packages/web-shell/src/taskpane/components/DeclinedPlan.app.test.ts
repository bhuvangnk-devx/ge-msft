// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { StreamAssistClient } from '@ge/gemini-client';
import {
  AssistSession,
  RuntimeHooks,
  completedEffectsExtension,
  installRuntimeExtensions,
} from '@ge/runtime';
import { TriggerRegistry } from '@ge/triggers';
import { PanelController } from '../../controller.js';
import { installFakeExcel, type ExcelSimulator } from '../../test-harness/index.js';
import { selectBridge } from '../select-bridge.js';
import { App } from './App.js';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let sim: ExcelSimulator;
let root: Root;
let container: HTMLDivElement;
let controller: PanelController;
let session: AssistSession;

beforeEach(() => {
  localStorage.clear();
  vi.spyOn(window, 'focus').mockImplementation(() => {});
  sim = installFakeExcel();
  const client = new StreamAssistClient(
    { getAccessToken: async () => 'test-token' },
    { assistant: { project: 'test', location: 'global', engine: 'test' } },
    async () => new Response('[]', { status: 200 }),
  );
  const bridge = selectBridge('excel')!;
  const hooks = new RuntimeHooks();
  const triggers = new TriggerRegistry();
  installRuntimeExtensions([completedEffectsExtension], { hooks, triggers });
  session = new AssistSession(bridge, client, {
    unit: { connectors: [], surfaceContext: { kind: 'excel' } },
    hooks,
    triggers,
  });
  controller = new PanelController(session, bridge);
  container = document.createElement('div');
  document.body.appendChild(container);
  root = createRoot(container);
  act(() => root.render(createElement(App, { controller, surface: 'excel' })));
});

afterEach(() => {
  controller.cancel();
  act(() => root.unmount());
  session.dispose();
  container.remove();
  sim.restore();
  vi.restoreAllMocks();
});

describe('a direct run the user declines (CIMB T10)', () => {
  it.each([
    ['Insert the answer into the sheet', 'No changes were made.'],
    ['Tolong masukkan jawaban ini ke dalam lembar kerja', 'Tidak ada perubahan yang dibuat.'],
  ])('%s: says that nothing changed and shows no failure', async (request, expected) => {
    let run: Promise<unknown> = Promise.resolve();
    await act(async () => {
      run = controller.runDirectCommands('set A1 7', request);
    });
    const deadline = Date.now() + 2000;
    while (!controller.getState().pendingPlan && Date.now() < deadline)
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 5));
      });
    expect(controller.getState().pendingPlan).toBeDefined();
    await act(async () => {
      controller.rejectPlan();
      await run;
    });

    expect(controller.getState().busy).toBe(false);
    expect(controller.getState().messages.at(-1)?.error).toBeUndefined();
    expect(container.textContent).not.toContain('did not complete');
    expect(container.textContent).toContain(expected);
  });
});
