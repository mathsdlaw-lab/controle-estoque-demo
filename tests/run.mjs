import { rodar } from './harness.mjs';
import { suites } from './suites.mjs';
import { suitesExcel } from './excel.mjs';

await rodar(suites.concat(suitesExcel));