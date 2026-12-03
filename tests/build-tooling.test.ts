import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { loadNycConfig } from '@istanbuljs/load-nyc-config';
import * as yaml from 'js-yaml';
import { getShareableYaml } from '../config/snippet.helpers';
import { buildReferenceDocSnippetExtracts } from '../config/build.documentation';
import { Dictionary, SnippetProcessedData } from '../config/helpers';

describe('Coverage configuration with the js-yaml override', () => {
  let directory: string;

  beforeEach(() => {
    directory = fs.mkdtempSync(path.join(os.tmpdir(), 'snippet-coverage-config-'));
  });

  describe('Build output carriage-return normalization', () => {
    test('removes every carriage return from snippet content while preserving line feeds', () => {
      const content = 'first\r\r\nsecond\rthird\n';
      const snippet: ISnippet = {
        host: 'EXCEL',
        api_set: { ExcelApi: 1.1 },
        platform: '',
        origin: '',
        created_at: 0,
        modified_at: 0,
        script: { content, language: 'typescript' },
        template: { content, language: 'html' },
        style: { content, language: 'css' },
        libraries: content,
      };

      expect(yaml.load(getShareableYaml(snippet, snippet))).toMatchObject({
        script: { content: 'first\nsecondthird\n' },
        template: { content: 'first\nsecondthird\n' },
        style: { content: 'first\nsecondthird\n' },
        libraries: 'first\nsecondthird\n',
      });
    });

    test('normalizes repeated carriage returns in extracted documentation functions', async () => {
      const originalDirectory = process.cwd();
      const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'snippet-doc-extract-'));
      try {
        process.chdir(directory);
        fs.mkdirSync('snippet-extractor-metadata');
        fs.mkdirSync('samples');
        const fullPath = path.join(directory, 'samples', 'test.yaml');
        fs.writeFileSync(fullPath, yaml.dump({
          script: { content: 'function run() {\r\n    console.log("one");\r\r\n    console.log("two");\n}' },
        }));
        fs.writeFileSync(path.join('snippet-extractor-metadata', 'excel.csv'), [
          'Package,Class,Member Name,Member ID or top-level category,SnippetIdInTheYAMLFile,MethodNameInTheSnippet',
          'Excel,Workbook,test,1,test,run',
        ].join('\r\n'));
        const snippets = new Dictionary<SnippetProcessedData>({
          test: {
            id: 'test', name: 'Test', fileName: 'test.yaml', relativePath: 'samples/test.yaml',
            fullPath, description: '', host: 'EXCEL', rawUrl: '', group: '', order: 0,
            api_set: { ExcelApi: 1.1 }, isPublic: true,
          },
        });
        const errors: Array<string | Error> = [];

        await buildReferenceDocSnippetExtracts(snippets, errors);

        expect(errors).toEqual([]);
        expect(yaml.load(fs.readFileSync(path.join('snippet-extractor-output', 'snippets.yaml'), 'utf8')))
          .toEqual({
            'Excel.Workbook#test:member(1)': [
              '// Link to full sample: https://raw.githubusercontent.com/OfficeDev/office-js-snippets/prod/samples/test.yaml\n\n' +
              'console.log("one");\nconsole.log("two");',
            ],
          });
      } finally {
        process.chdir(originalDirectory);
        fs.rmSync(directory, { recursive: true, force: true });
      }
    });
  });

  afterEach(() => {
    fs.rmSync(directory, { recursive: true, force: true });
  });

  test('loads YAML, inherited settings, and camel-cased options', async () => {
    fs.writeFileSync(path.join(directory, 'base.yaml'), 'extension:\n  - .ts\nreporter:\n  - text\n');
    fs.writeFileSync(
      path.join(directory, '.nycrc.yaml'),
      'extends: ./base.yaml\ncheck-coverage: true\nbranches: 80\n'
    );

    const config = await loadNycConfig({ cwd: directory, nycrcPath: '.nycrc.yaml' });

    expect(config).toMatchObject({
      cwd: directory,
      extension: ['.ts'],
      reporter: ['text'],
      checkCoverage: true,
      branches: 80,
    });
  });

  test('rejects malformed YAML instead of ignoring configuration errors', async () => {
    fs.writeFileSync(path.join(directory, '.nycrc.yaml'), 'extension: [\n');

    await expect(loadNycConfig({ cwd: directory, nycrcPath: '.nycrc.yaml' })).rejects.toThrow();
  });
});
