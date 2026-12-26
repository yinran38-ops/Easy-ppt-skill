/** Compatibility entry point for older commands. All layouts now use Python. */
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';

const [command,...args] = process.argv.slice(2);
const render = command === 'render';
const file = fileURLToPath(new URL(render ? './render.py' : './sdust.py',import.meta.url));
const python = process.env.PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
const result = spawnSync(python,[file,...(render ? args : [command || '--help',...args])],{stdio:'inherit'});
if (result.error) console.error(result.error.message);
process.exitCode = result.status ?? 1;
