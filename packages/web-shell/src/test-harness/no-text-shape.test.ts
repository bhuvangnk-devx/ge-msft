// @vitest-environment jsdom
import { describe, it, expect, afterEach } from 'vitest';
import { mountStack, type MountedStack } from './mount-stack.js';
import { createApplicationRuntime } from '../runtime-extensions.js';
import { scriptedClient } from './scripted-client.js';
import {
  installFakePowerPoint,
  powerPointSeed,
  type PowerPointSimulator,
} from './fake-powerpoint.js';

let sim: PowerPointSimulator | undefined;
let stack: MountedStack | undefined;

afterEach(() => {
  stack?.unmount();
  sim?.restore();
  stack = undefined;
  sim = undefined;
});

/** Type one direct format-shape command, approve it, and return the pane text once it ends. */
async function runTyped(shape: string): Promise<string> {
  sim = installFakePowerPoint(
    powerPointSeed({
      slides: [
        { id: 'slide-1', shapes: [{ text: 'Revenue' }, { type: 'Line', name: 'Divider line' }] },
      ],
    } as Parameters<typeof powerPointSeed>[0]),
  );
  // The app's own extensions: the `task:verify` hook is what ends a refused run with an error.
  const { hooks, triggers } = createApplicationRuntime();
  stack = mountStack({ surface: 'powerpoint', client: scriptedClient([]), hooks, triggers });
  const { controller, container } = stack;
  const run = controller.runDirectCommands(
    `/format-shape slide=1 shape="${shape}" line=#C00000 fontSize=24`,
  );
  for (let i = 0; i < 100 && !controller.getState().messages.at(-1)?.error; i++) {
    await stack.act(() => {
      if (controller.getState().pendingPlan) controller.approvePlan();
    });
    await new Promise((r) => setTimeout(r, 10));
  }
  await run;
  await stack.flush();
  return container.textContent ?? '';
}

describe('a typed font change that PowerPoint refuses (N1)', () => {
  it('says the shape has no text', async () => {
    const text = await runTyped('slide-1-shape-1');
    expect(text).toContain('This shape has no text');
    expect(text).not.toContain("That didn't finish");
  });

  it('says the shape was not found when the command uses its name', async () => {
    const text = await runTyped('Divider line');
    expect(text).toContain('This shape was not found');
    expect(text).not.toContain("That didn't finish");
  });
});
