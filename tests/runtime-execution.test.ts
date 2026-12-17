import {
  runExcelSnippetTest,
  runWordSnippetTest,
  runPowerPointSnippetTest,
  runCommonApiSnippetTest,
} from './helpers/snippet-test-runner';
import * as path from 'path';
import * as ts from 'typescript';
import { runInNewContext } from 'vm';
import {
  createWordMock,
  MockSensitivityLabelAbacAttribute,
  WordMockOptions,
  createPowerPointMock,
  PowerPointMockOptions,
} from './helpers/mock-factories';
import { loadSnippetByPath } from './helpers/test-helpers';
import { executeSnippetCode, createMockDocument, clickButton } from './helpers/snippet-runtime';

describe('Runtime Execution Tests - Excel', () => {
  let consoleSpy: jest.SpyInstance;
  let consoleErrorSpy: jest.SpyInstance;

  beforeEach(() => {
    (global as any).Excel = undefined;
    (global as any).Office = undefined;
    consoleSpy = jest.spyOn(console, 'log').mockImplementation(() => {});
    consoleErrorSpy = jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  test('Excel: basic-api-call executes without runtime errors', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '01-basics', 'basic-api-call.yaml'),
      assertions: ({ mockContext, mockRange }) => {
        // Verify Excel.run was called
        expect(mockContext).toBeDefined();

        // Verify range operations
        expect(mockContext.workbook.getSelectedRange).toHaveBeenCalled();
        expect(mockRange.load).toHaveBeenCalledWith('address');
        expect(mockRange.format.fill.color).toBe('yellow');
        expect(mockContext.sync).toHaveBeenCalled();

        // Verify console output
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('The range address was'));

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  const columnIdsSnippetPath = path.join('samples', 'excel', '46-table', 'track-table-column-ids.yaml');

  test('Excel: column ID setup refreshes the selected ID from the created table', async () => {
    const { mockWorksheet, mockRange, mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      buttonId: 'setup',
    });
    const table = mockWorksheet.tables.add.mock.results[0].value;
    expect(table.name).toBe('InventoryTable');
    expect(mockRange.values).toEqual([
      ['Product', 'Quantity', 'Unit price'],
      ['Almonds', 20, 7.5],
      ['Coffee', 15, 34.5],
      ['Chocolate', 30, 9.56],
    ]);
    expect(table.columns.getItem).toHaveBeenCalledWith('Quantity');
    expect(table.columns.items[1].load).toHaveBeenCalledWith('id');
    expect(mockDocument.getElementById('column-id').value).toBe('42');
    mockDocument.getElementById('column-id').value = '999';
    await clickButton(buttonHandlers, 'setup');
    expect(mockDocument.getElementById('column-id').value).toBe('42');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: listing column IDs logs loaded properties instead of client objects', async () => {
    const { mockWorksheet } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      buttonId: 'list-column-ids',
    });
    const columns = mockWorksheet.tables.getItem.mock.results[0].value.columns;
    expect(columns.load).toHaveBeenCalledWith('items/id,items/name,items/index');
    expect(consoleSpy).toHaveBeenCalledWith('Column:', { id: 42, name: 'Quantity', index: 1 });
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([42, 0])('Excel: column lookup passes numeric ID %i, not an index or string', async (columnId) => {
    const { mockWorksheet, mockContext, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      skipButtonClick: true,
      elementValues: { 'column-id': String(columnId) },
    });
    const columns = mockWorksheet.tables.getItem('InventoryTable').columns;
    const quantityColumn = columns.getItem('Quantity');
    quantityColumn.id = columnId;
    await clickButton(buttonHandlers, 'get-column-by-id');

    expect(columns.getItemOrNullObject).toHaveBeenCalledWith(columnId);
    expect(quantityColumn.load).toHaveBeenCalledWith('id,name,index');
    expect(consoleSpy).toHaveBeenCalledWith('Column found by ID:', {
      id: columnId,
      name: 'Quantity',
      index: 1,
    });
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['get-column-by-id', 'rename-column', 'delete-column'])(
    'Excel: %s handles a missing column without reading null properties',
    async (buttonId) => {
      const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      const { mockWorksheet, buttonHandlers } = await runExcelSnippetTest({
        snippetPath: columnIdsSnippetPath,
        skipButtonClick: true,
        elementValues: { 'column-id': '12345' },
      });
      const columns = mockWorksheet.tables.getItem('InventoryTable').columns;
      const missingColumn = columns.getItemOrNullObject(12345);
      for (const property of ['id', 'name', 'index']) {
        Object.defineProperty(missingColumn, property, {
          get() {
            throw new Error(`Cannot read ${property} on a null column.`);
          },
          set() {
            throw new Error(`Cannot set ${property} on a null column.`);
          },
        });
      }
      columns.getItemOrNullObject.mockReturnValue(missingColumn);
      await clickButton(buttonHandlers, buttonId);

      expect(warnSpy).toHaveBeenCalledWith('No column with ID 12345 exists in InventoryTable.');
      expect(missingColumn.load).not.toHaveBeenCalled();
      expect(missingColumn.delete).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test.each(['', ' ', 'not-a-number', '1.5', '9007199254740992'])(
    'Excel: invalid column ID %j reports an error before accessing Office',
    async (input) => {
      const { mockContext } = await runExcelSnippetTest({
        snippetPath: columnIdsSnippetPath,
        buttonId: 'get-column-by-id',
        elementValues: { 'column-id': input },
      });
      expect(mockContext.workbook.worksheets.getItem).not.toHaveBeenCalled();
      expect(consoleErrorSpy).toHaveBeenCalledWith(
        expect.objectContaining({ message: 'Enter an integer column ID from List column IDs.' })
      );
    }
  );

  test('Excel: renaming a column is a separate mutation from reading its properties', async () => {
    const { mockWorksheet, mockContext } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      buttonId: 'rename-column',
      elementValues: { 'column-id': '42' },
    });
    const columns = mockWorksheet.tables.getItem.mock.results[0].value.columns;
    expect(columns.getItemOrNullObject).toHaveBeenCalledWith(42);
    expect(columns.items[1].name).toBe('Units');
    expect(columns.items[1].load).not.toHaveBeenCalled();
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  const usedRangeSnippetPath = path.join('samples', 'excel', '54-worksheet', 'worksheet-used-range.yaml');

  test.each([
    { scenario: 'values and formatting', allIsNull: false, valuesIsNull: false },
    { scenario: 'formatting only', allIsNull: false, valuesIsNull: true },
    { scenario: 'blank worksheet', allIsNull: true, valuesIsNull: true },
  ])('Excel: used range comparison handles $scenario', async ({ allIsNull, valuesIsNull }) => {
    const { mockWorksheet, mockRange, mockContext, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: usedRangeSnippetPath,
      skipButtonClick: true,
    });
    const createUsedRange = (isNullObject: boolean, address: string) => ({
      ...mockRange,
      isNullObject,
      get address() {
        if (isNullObject) {
          throw new Error('Cannot read the address of a null range.');
        }
        return address;
      },
      load: jest.fn(() => {
        if (isNullObject) {
          throw new Error('Cannot load properties of a null range.');
        }
      }),
    });
    const usedRange = createUsedRange(allIsNull, 'Sample!B2:H8');
    const valuesRange = createUsedRange(valuesIsNull, 'Sample!B2:D5');
    mockWorksheet.getUsedRangeOrNullObject
      .mockReturnValueOnce(usedRange)
      .mockReturnValueOnce(valuesRange);

    await clickButton(buttonHandlers, 'compare-used-ranges');

    expect(mockWorksheet.getUsedRangeOrNullObject.mock.calls).toEqual([[], [true]]);
    expect(mockContext.workbook.worksheets.getItem).toHaveBeenCalledWith('Sample');
    for (const [range, label, emptyMessage] of [
      [usedRange, 'Values or formatting:', 'Values or formatting: no used cells. The worksheet is blank.'],
      [valuesRange, 'Values only:', 'Values only: no cells with values.'],
    ] as const) {
      if (range.isNullObject) {
        expect(range.load).not.toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith(emptyMessage);
      } else {
        expect(range.load).toHaveBeenCalledWith('address,rowCount,columnCount');
        expect(consoleSpy).toHaveBeenCalledWith(label, {
          address: range.address,
          rows: range.rowCount,
          columns: range.columnCount,
        });
      }
    }
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([false, true])('Excel: inserting a leading column handles an existing Notes column (%s)', async (exists) => {
    const { mockWorksheet, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      skipButtonClick: true,
    });
    const columns = mockWorksheet.tables.getItem('InventoryTable').columns;
    if (exists) {
      columns.items[0].name = 'Notes';
    }
    await clickButton(buttonHandlers, 'insert-leading-column');

    expect(columns.getItemOrNullObject).toHaveBeenCalledWith('Notes');
    if (exists) {
      expect(columns.add).not.toHaveBeenCalled();
      expect(consoleSpy).toHaveBeenCalledWith('The Notes column already exists. Set up resets the sample.');
    } else {
      expect(columns.add).toHaveBeenCalledWith(0, [['Notes'], ['Restock'], [''], ['Promotion']]);
    }
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: deleting a column uses its ID and does not read a deleted object', async () => {
    const { mockWorksheet, mockContext } = await runExcelSnippetTest({
      snippetPath: columnIdsSnippetPath,
      buttonId: 'delete-column',
      elementValues: { 'column-id': '42' },
    });
    const columns = mockWorksheet.tables.getItem.mock.results[0].value.columns;
    expect(columns.getItemOrNullObject).toHaveBeenCalledWith(42);
    expect(columns.items[1].delete).toHaveBeenCalledTimes(1);
    expect(columns.items[1].load).not.toHaveBeenCalled();
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    ['clear-values', 'Contents'],
    ['clear-all', 'All'],
  ])('Excel: %s clears only the sample worksheet', async (buttonId, clearMode) => {
    const { mockWorksheet, mockRange, mockContext } = await runExcelSnippetTest({
      snippetPath: usedRangeSnippetPath,
      buttonId,
    });
    expect(mockContext.workbook.worksheets.getItem).toHaveBeenCalledWith('Sample');
    expect(mockWorksheet.getRange).toHaveBeenCalledWith();
    expect(mockRange.clear).toHaveBeenCalledWith(clearMode);
    expect(mockContext.sync).toHaveBeenCalledTimes(1);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  const sensitivitySnippetPath = path.join('samples', 'excel', '98-preview-apis', 'manage-sensitivity-labels.yaml');

  test.each([
    ['LabelingEnabled', 'Sensitivity labeling is enabled.'],
    ['LabelingDisabled', 'Sensitivity labeling is disabled.'],
    ['LabelingPolicyNotFound', 'No sensitivity labeling policy was found.'],
    ['NoLicense', "The current user doesn't have a valid sensitivity labeling license."],
    ['AttributeBasedAccessControlEnabled', 'Unknown labeling capability: AttributeBasedAccessControlEnabled'],
  ])('Excel: catalog status %s displays the expected message', async (labelingCapability, expectedMessage) => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-status',
      mockOptions: { labelingCapability },
    });
    expect(mockContext.sensitivityLabelsCatalog?.load).toHaveBeenCalledWith('getLabelingCapability');
    expect(mockContext.sync).toHaveBeenCalledTimes(1);
    expect(consoleSpy).toHaveBeenCalledWith(expectedMessage);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['get-catalog-status', 'get-available-labels', 'get-catalog-attributes'])(
    'Excel: %s reports an unavailable catalog',
    async (buttonId) => {
      const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      const { mockContext } = await runExcelSnippetTest({
        snippetPath: sensitivitySnippetPath,
        buttonId,
        mockOptions: { sensitivityLabelCatalogAvailable: false },
      });
      expect(warnSpy).toHaveBeenCalledWith(
        "The sensitivity label catalog isn't available in this version of Excel."
      );
      expect(mockContext.sync).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test.each(['populated', 'empty'])('Excel: catalog attributes handle %s values', async (valueState) => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: {
        sensitivityLabelAttributeValuesEmpty: valueState === 'empty',
      },
    });
    const getAttributes = mockContext.sensitivityLabelsCatalog!.getAttributes;
    expect(getAttributes).toHaveBeenCalledTimes(1);
    expect(mockContext.sensitivityLabelsCatalog?.load).toHaveBeenCalledWith('getLabelingCapabilities');
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleSpy).toHaveBeenCalledWith(
      'ABAC attribute: Department',
      {
        dataType: 'StringValue',
        dataTypeDescription: 'String',
        displayOrder: 1,
        isActive: true,
        isMultiValued: false,
        values: valueState === 'populated' ? [
          { displayName: 'Engineering', displayOrder: 1, id: 'engineering', isActive: true },
          { displayName: 'Finance', displayOrder: 2, id: 'finance', isActive: false },
        ] : [],
      }
    );
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: an empty attribute catalog reports no attributes', async () => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: {
        sensitivityLabelAttributesEmpty: true,
      },
    });
    expect(mockContext.sensitivityLabelsCatalog?.getAttributes).toHaveBeenCalledTimes(1);
    expect(mockContext.sync).toHaveBeenCalledTimes(2);
    expect(consoleSpy).toHaveBeenCalledWith('No ABAC attributes are available in the sensitivity label catalog.');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    { labelingCapabilities: [] },
    { labelingCapabilities: ['LabelingEnabled'] },
  ])('Excel: catalog attributes require ABAC capability (%j)', async ({ labelingCapabilities }) => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: { labelingCapabilities },
    });
    expect(mockContext.sensitivityLabelsCatalog?.getAttributes).not.toHaveBeenCalled();
    expect(mockContext.sync).toHaveBeenCalledTimes(1);
    expect(warnSpy).toHaveBeenCalledWith("ABAC attributes aren't enabled or available for the current user.");
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    ['BooleanValue', 'Boolean'],
    ['DateValue', 'Date'],
    ['NumberValue', 'Number'],
    ['StringValue', 'String'],
    ['Unknown', 'Unknown'],
    ['FutureType', 'Unrecognized (FutureType)'],
  ])('Excel: catalog attribute data type %s is described', async (dataType, dataTypeDescription) => {
    await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelAttributeDataType: dataType },
    });
    expect(consoleSpy).toHaveBeenCalledWith(
      'ABAC attribute: Department',
      expect.objectContaining({ dataType, dataTypeDescription })
    );
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: available labels populate enabled options and grouped sublabels without duplicates', async () => {
    const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-available-labels',
    });
    await clickButton(buttonHandlers, 'get-available-labels');
    expect(mockContext.sensitivityLabelsCatalog?.getLabels).toHaveBeenCalledTimes(2);
    expect(mockContext.sensitivityLabelsCatalog?.getLabels.mock.results[0].value.load).toHaveBeenCalledWith(
      'items/color,items/id,items/isAbacAttributesRequired,items/isAbacEnabled,items/isEnabled,' +
      'items/name,items/order,items/protectionType,items/siteId,items/tooltip,' +
      'items/children/items/id,items/children/items/name,items/children/items/isEnabled'
    );
    const options = mockDocument.getElementById('label-id').options;
    expect(options).toHaveLength(4);
    expect(options[0].value).toBe('');
    expect(options[1]).toMatchObject({ value: 'general-label', disabled: false });
    expect(options[2]).toMatchObject({ value: 'disabled-label', disabled: true });
    expect(options[3].label).toBe('Confidential');
    expect(options[3].children).toEqual([
      expect.objectContaining({ value: 'engineering-label', disabled: false }),
      expect.objectContaining({ value: 'retired-label', disabled: true }),
    ]);
    expect(options.some(option => option.value === 'parent-label')).toBe(false);
    expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('Engineering (engineering-label)'));
    expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('ABAC enabled: No\n  ABAC attributes required: No'));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: an empty label catalog leaves only the placeholder', async () => {
    const { mockDocument } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-available-labels',
      mockOptions: { sensitivityLabelsEmpty: true },
    });
    expect(mockDocument.getElementById('label-id').options).toHaveLength(1);
    expect(consoleSpy).toHaveBeenCalledWith('No sensitivity labels are available for the current user.');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([false, true])('Excel: getting a workbook label handles null label: %s', async (isNullObject) => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-workbook-label',
      mockOptions: { sensitivityLabelIsNullObject: isNullObject },
    });
    const getCurrentLabel = mockContext.workbook.sensitivityLabel.getCurrentOrNullObject;
    expect(getCurrentLabel).toHaveBeenCalledTimes(1);
    expect(getCurrentLabel.mock.results[0].value.load).toHaveBeenCalledWith(
      'color,id,isAbacAttributesRequired,isAbacEnabled,isEnabled,name,order,protectionType,siteId,tooltip'
    );
    expect(mockContext.sync).toHaveBeenCalledTimes(1);
    expect(consoleSpy).toHaveBeenCalledWith(isNullObject
      ? "The workbook doesn't have a sensitivity label."
      : expect.stringContaining('Current workbook sensitivity label:\n\nGeneral\n  ID: general-label'));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    { enabled: false, empty: false },
    { enabled: true, empty: false },
    { enabled: true, empty: true },
  ])('Excel: workbook label displays ABAC values (%j)', async ({ enabled, empty }) => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-workbook-label',
      mockOptions: {
        sensitivityLabelAbacEnabled: enabled,
        sensitivityLabelAttributeValuesEmpty: empty,
      },
    });
    const currentLabel = mockContext.workbook.sensitivityLabel.getCurrentOrNullObject.mock.results[0].value;
    expect(currentLabel.load).toHaveBeenCalledTimes(enabled ? 2 : 1);
    if (enabled) {
      expect(currentLabel.load).toHaveBeenLastCalledWith('abacAttributeValues');
    }
    expect(mockContext.sync).toHaveBeenCalledTimes(enabled ? 2 : 1);
    expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining(
      `ABAC enabled: ${enabled ? 'Yes' : 'No'}\n  ABAC attributes required: ${enabled ? 'Yes' : 'No'}`
    ));
    expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining(
      `ABAC attribute values: ${enabled && !empty
        ? 'Engineering (ID: engineering, order: 1, active: Yes), Finance (ID: finance, order: 2, active: No)'
        : 'None'}`
    ));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    ['AdminDefined', 'Defined by an administrator'],
    ['UserDefined', 'Defined by the user'],
    ['NoProtection', 'No protection'],
    ['FutureProtection', 'Unknown (FutureProtection)'],
  ])('Excel: workbook label protection %s is described', async (protectionType, description) => {
    await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-workbook-label',
      mockOptions: { sensitivityLabelProtectionType: protectionType },
    });
    expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining(`Protection type: ${description}`));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['Success', 'DocumentReadOnly', 'LabelNotFound', 'AbacAttributesRequired'])(
    'Excel: setting a workbook label handles result %s',
    async (updateResult) => {
      const { mockContext } = await runExcelSnippetTest({
        snippetPath: sensitivitySnippetPath,
        buttonId: 'set-workbook-label',
        elementValues: { 'label-id': 'engineering-label' },
        mockOptions: { sensitivityLabelUpdateResult: updateResult },
      });
      expect(mockContext.workbook.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('engineering-label');
      expect(mockContext.sync).toHaveBeenCalledTimes(1);
      if (updateResult === 'Success') {
        expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label to the workbook.');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      } else {
        expect(consoleErrorSpy).toHaveBeenCalledWith(`The sensitivity label wasn't applied. Status: ${updateResult}`);
        expect(consoleSpy).not.toHaveBeenCalled();
      }
    }
  );

  test('Excel: setting a label without a selection warns without updating the workbook', async () => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'set-workbook-label',
    });
    expect(warnSpy).toHaveBeenCalledWith('Get available labels and select a label first.');
    expect(mockContext.workbook.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
    expect(mockContext.sync).not.toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([false, true])('Excel: catalog attributes render repeatable selection controls (multiple: %s)', async (multiple) => {
    const { mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelAttributeMultiValued: multiple },
    });
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    const container = mockDocument.getElementById('abac-attributes');
    const controls = container.querySelectorAll('select');
    expect(controls).toHaveLength(1);
    expect(controls[0]).toMatchObject({ name: 'Department', multiple });
    expect(controls[0].options.map(option => option.value)).toEqual(multiple ? ['engineering'] : ['', 'engineering']);
    expect(container.children[0].children[0]).toMatchObject({
      htmlFor: controls[0].id,
      textContent: `Department (${multiple ? 'select one or more' : 'select one'})`,
    });
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: inactive catalog attributes do not render selection controls', async () => {
    const { mockDocument } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelAttributeActive: false },
    });
    expect(mockDocument.getElementById('abac-attributes').querySelectorAll('select')).toHaveLength(0);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([false, true])('Excel: applying ABAC values passes only selected active values (multiple: %s)', async (multiple) => {
    const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      elementValues: { 'label-id': 'engineering-label' },
      mockOptions: {
        sensitivityLabelAttributeMultiValued: multiple,
        sensitivityLabelFinanceValueActive: multiple,
      },
    });
    const select = mockDocument.getElementById('abac-attributes').querySelectorAll('select')[0];
    select.options.forEach(option => { option.selected = option.value !== ''; });
    await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
    expect(mockContext.workbook.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith(
      'engineering-label',
      {
        abacAttributes: [{
          dataType: 'StringValue',
          displayName: 'Department',
          displayOrder: 1,
          isActive: true,
          isMultiValued: multiple,
          values: [
            { displayName: 'Engineering', displayOrder: 1, id: 'engineering', isActive: true },
            ...(multiple ? [{ displayName: 'Finance', displayOrder: 2, id: 'finance', isActive: true }] : []),
          ],
        }],
      }
    );
    expect(mockContext.sensitivityLabelsCatalog?.getAttributes).toHaveBeenCalledTimes(2);
    expect(mockContext.sync).toHaveBeenCalledTimes(5);
    expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label and ABAC attributes to the workbook.');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: applying ABAC values supports multiple attributes and omits unselected attributes', async () => {
    const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      skipButtonClick: true,
      elementValues: { 'label-id': 'engineering-label' },
    });
    const catalog = mockContext.sensitivityLabelsCatalog!;
    const attribute = catalog.getAttributes().value[0];
    const attributes = [
      attribute,
      { ...attribute, displayName: 'Region', displayOrder: 2 },
      { ...attribute, displayName: 'Project', displayOrder: 3 },
    ];
    catalog.getAttributes.mockReturnValue({ value: attributes });
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    const selects = mockDocument.getElementById('abac-attributes').querySelectorAll('select');
    expect(selects.map(select => select.name)).toEqual(['Department', 'Region', 'Project']);
    selects.slice(0, 2).forEach(select => {
      select.options.find(option => option.value === 'engineering')!.selected = true;
    });
    await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
    expect(mockContext.workbook.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith(
      'engineering-label',
      { abacAttributes: attributes.slice(0, 2).map(attribute => ({
        ...attribute,
        values: [attribute.values[0]],
      })) }
    );
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    ['no label', '', true, 'Get available labels and select a label first.'],
    ['no controls', 'engineering-label', false, 'Get catalog attributes and select attribute values first.'],
    ['no values', 'engineering-label', true, 'Select at least one ABAC attribute value first.'],
  ])('Excel: applying ABAC values with %s warns without updating', async (_case, labelId, loadAttributes, message) => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const { mockContext, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      skipButtonClick: true,
      elementValues: { 'label-id': labelId },
    });
    if (loadAttributes) {
      await clickButton(buttonHandlers, 'get-catalog-attributes');
    }
    await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
    expect(warnSpy).toHaveBeenCalledWith(message);
    expect(mockContext.workbook.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['missing attribute', 'inactive attribute', 'inactive value', 'removed value', 'single-valued attribute'])(
    'Excel: applying ABAC values rejects stale policy selections (%s)',
    async (change) => {
      const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
        snippetPath: sensitivitySnippetPath,
        buttonId: 'get-catalog-attributes',
        elementValues: { 'label-id': 'engineering-label' },
        mockOptions: {
          sensitivityLabelAttributeMultiValued: true,
          sensitivityLabelFinanceValueActive: true,
        },
      });
      const select = mockDocument.getElementById('abac-attributes').querySelectorAll('select')[0];
      select.options.forEach(option => { option.selected = true; });
      const catalog = mockContext.sensitivityLabelsCatalog!;
      const attributes = catalog.getAttributes.mock.results[0].value.value;
      if (change === 'missing attribute') {
        attributes.length = 0;
      } else if (change === 'inactive attribute') {
        attributes[0].isActive = false;
      } else if (change === 'inactive value') {
        attributes[0].values[0].isActive = false;
      } else if (change === 'removed value') {
        attributes[0].values.pop();
      } else {
        attributes[0].isMultiValued = false;
      }
      catalog.getAttributes.mockReturnValue({ value: attributes });
      await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
      expect(warnSpy).toHaveBeenCalledWith(
        'The attribute selections are no longer valid. Get catalog attributes and select values again.'
      );
      expect(mockContext.workbook.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test.each(['catalog', 'ABAC capability'])('Excel: applying ABAC values reports unavailable %s', async (unavailable) => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const { mockContext, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
      elementValues: { 'label-id': 'engineering-label' },
    });
    if (unavailable === 'catalog') {
      mockContext.sensitivityLabelsCatalog = undefined;
    } else {
      mockContext.sensitivityLabelsCatalog!.getLabelingCapabilities = ['LabelingEnabled'];
    }
    await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
    expect(warnSpy).toHaveBeenCalledWith(unavailable === 'catalog'
      ? "The sensitivity label catalog isn't available in this version of Excel."
      : "ABAC attributes aren't enabled or available for the current user.");
    expect(mockContext.workbook.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['AbacAttributesNotAllowed', 'AbacAttributesRequired', 'DocumentReadOnly'])(
    'Excel: applying ABAC values reports update status %s',
    async (status) => {
      const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
        snippetPath: sensitivitySnippetPath,
        buttonId: 'get-catalog-attributes',
        elementValues: { 'label-id': 'engineering-label' },
        mockOptions: { sensitivityLabelUpdateResult: status },
      });
      const select = mockDocument.getElementById('abac-attributes').querySelectorAll('select')[0];
      select.options.find(option => option.value === 'engineering')!.selected = true;
      await clickButton(buttonHandlers, 'set-workbook-label-with-attributes');
      expect(mockContext.workbook.sensitivityLabel.tryToUpdate).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).toHaveBeenCalledWith(`The sensitivity label wasn't applied. Status: ${status}`);
      expect(consoleSpy).not.toHaveBeenCalledWith('Applied the sensitivity label and ABAC attributes to the workbook.');
    }
  );

  test('Excel: refreshing attributes clears selections when ABAC becomes unavailable', async () => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const { mockContext, mockDocument, buttonHandlers } = await runExcelSnippetTest({
      snippetPath: sensitivitySnippetPath,
      buttonId: 'get-catalog-attributes',
    });
    mockContext.sensitivityLabelsCatalog!.getLabelingCapabilities = [];
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    expect(mockDocument.getElementById('abac-attributes').querySelectorAll('select')).toHaveLength(0);
    expect(warnSpy).toHaveBeenCalledWith("ABAC attributes aren't enabled or available for the current user.");
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: basic-common-api-call executes without runtime errors', async () => {
    await runCommonApiSnippetTest({
      snippetPath: path.join('samples', 'excel', '01-basics', 'basic-common-api-call.yaml'),
      assertions: ({ Office }) => {
        // Verify Common API was called
        expect(Office.context.document.getSelectedDataAsync).toHaveBeenCalled();

        // Verify console output
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('The selected data is'));

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([false, true])('Excel: registers linked entity domains (existing: %s)', async (exists) => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-linked-entities.yaml'),
      buttonId: 'register-domains',
      mockOptions: { linkedEntityDomainExists: exists },
    });
    const domains = mockContext.workbook.linkedEntityDataDomains;
    expect(domains.add.mock.calls).toEqual([
      [{
        dataProvider: 'Contoso', id: 'products', name: 'Products',
        loadFunctionId: 'LINKEDENTITYLOADSERVICE.CONTOSOLOADSERVICE',
        periodicRefreshInterval: 300, supportedRefreshModes: ['Manual', 'OnLoad', 'Periodic'],
      }],
      [{
        dataProvider: 'Contoso', id: 'categories', name: 'Categories',
        loadFunctionId: 'LINKEDENTITYLOADSERVICE.CONTOSOLOADSERVICE',
        periodicRefreshInterval: 300, supportedRefreshModes: ['Manual', 'OnLoad', 'Periodic'],
      }],
      [{
        dataProvider: 'Contoso', id: 'suppliers', name: 'Suppliers',
        loadFunctionId: 'LINKEDENTITYLOADSERVICE.CONTOSOLOADSERVICE',
      }],
    ]);
    domains.items.forEach((domain) => expect(domain.delete).toHaveBeenCalledTimes(exists ? 1 : 0));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Excel: linked entity setup registers refresh notifications', async () => {
    const { mockContext } = await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-linked-entities.yaml'),
      buttonId: 'setup',
    });
    const domains = mockContext.workbook.linkedEntityDataDomains;
    expect(domains.onRefreshCompleted.add).toHaveBeenCalledTimes(1);
    const handler = domains.onRefreshCompleted.add.mock.calls[0][0];
    await handler({ id: 'products', serviceId: 268436224, refreshed: true });
    expect(consoleSpy).toHaveBeenCalledWith('Domain refreshed: products; succeeded: true');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
    await handler({ id: 'products', serviceId: 268436224, refreshed: false, errors: ['Provider unavailable'] });
    expect(consoleErrorSpy).toHaveBeenCalledWith('Linked entity refresh errors:', ['Provider unavailable']);
  });

  test.each(['setup', 'insert-product', 'get-product', 'get-domains', 'refresh-product', 'refresh-domains'])(
    'Excel: linked entities %s action executes without runtime errors',
    async (buttonId) => {
      const { mockContext, mockRange, mockWorksheet } = await runExcelSnippetTest({
        snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-linked-entities.yaml'),
        buttonId,
        mockOptions: { rangeValuesAsJson: [[{
          type: 'LinkedEntity', text: 'Chai',
          id: { entityId: 'P1', domainId: 'products', serviceId: 268436224, culture: 'en-US' },
        }]] },
      });
      const domains = mockContext.workbook.linkedEntityDataDomains;
      if (buttonId === 'insert-product') {
        expect(mockWorksheet.getRange).toHaveBeenCalledWith('A2');
        expect(mockRange.valuesAsJson).toEqual([[{
          type: 'LinkedEntity', text: 'Chai', basicType: 'Error', basicValue: '#VALUE!',
          id: { entityId: 'P1', domainId: 'products', serviceId: 268436224, culture: 'en-US' },
        }]]);
        expect(mockRange.formulas).toEqual([['=A2.[Unit Price]', '=A2.Category', '=A2.Supplier']]);
      } else if (buttonId === 'get-product') {
        expect(mockRange.load).toHaveBeenCalledWith('valuesAsJson');
        expect(consoleSpy).toHaveBeenCalledWith('Chai linked entity:', mockRange.valuesAsJson[0][0]);
      } else if (buttonId === 'refresh-product') {
        expect(domains.getItem).toHaveBeenCalledWith('products');
        expect(domains.items[0].refresh).toHaveBeenCalledTimes(1);
      } else if (buttonId === 'refresh-domains') {
        expect(domains.refreshAll).toHaveBeenCalledTimes(1);
      } else if (buttonId === 'get-domains') {
        expect(domains.load).toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith('Domain settings:', expect.objectContaining({ id: 'products' }));
      } else {
        expect(mockContext.workbook.worksheets.add).toHaveBeenCalledWith('Sample');
        expect(mockWorksheet.activate).toHaveBeenCalledTimes(1);
      }
      expect(mockContext.sync).toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test('Excel: linked entity inspection reports a missing product', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-linked-entities.yaml'),
      buttonId: 'get-product',
    });
    expect(consoleErrorSpy).toHaveBeenCalledWith(expect.objectContaining({
      message: 'A2 is not a linked entity. Register the domains and insert the product first.',
    }));
  });

  test.each([
    {
      details: { valueBefore: 'Merchant', valueAfter: 42, valueTypeBefore: 'String', valueTypeAfter: 'Double' },
      expectedLog: 'Change at B2: was Merchant(String), now is 42(Double)',
      isError: false,
    },
    {
      details: { valueBefore: 42, valueAfter: '#DIV/0!', valueTypeBefore: 'Double', valueTypeAfter: 'Error' },
      expectedLog: 'Change at B2: was 42(Double), now is #DIV/0!(Error)',
      isError: true,
    },
    {
      details: undefined,
      expectedLog: 'Edit one table cell at a time to inspect its value and type.',
      isError: false,
    },
  ])('Excel: table change details reports $expectedLog', async ({ details, expectedLog, isError }) => {
    const { mockContext, mockWorksheet } = await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '30-events', 'data-change-event-details.yaml'),
      buttonId: 'register-handler',
    });

    expect(mockContext.workbook.worksheets.getItem).toHaveBeenCalledWith('Sample');
    expect(mockWorksheet.tables.getItem).toHaveBeenCalledWith('ExpensesTable');
    const changedEvent = mockWorksheet.tables.getItem.mock.results[0].value.onChanged;
    expect(changedEvent.add).toHaveBeenCalledTimes(1);
    const handler = changedEvent.add.mock.calls[0][0];
    await handler({ address: 'B2', details });

    expect(consoleSpy).toHaveBeenCalledWith(expectedLog);
    if (isError) {
      expect(consoleSpy).toHaveBeenCalledWith('The updated cell contains an error:', '#DIV/0!');
    } else {
      expect(consoleSpy).not.toHaveBeenCalledWith('The updated cell contains an error:', expect.anything());
    }
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });
  test.each([
    { basicType: 'Error', basicValue: '#UNKNOWN!' },
    { basicType: 'String', basicValue: 'Unsupported value' },
    { basicType: 'Double', basicValue: 42 },
    { basicType: 'Boolean', basicValue: false },
  ])('Excel: inspects an unavailable value with $basicType fallback', async (fallback) => {
    const unavailableValue = { type: 'NotAvailable', ...fallback };
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-error-values.yaml'),
      buttonId: 'inspect-unavailable-value',
      mockOptions: { rangeValuesAsJson: [[unavailableValue]] },
      assertions: ({ mockContext, mockRange, mockWorksheet }) => {
        expect(mockContext.workbook.worksheets.getItem).toHaveBeenCalledWith('Sample');
        expect(mockWorksheet.getRange).toHaveBeenCalledWith('B1');
        expect(mockRange.load).toHaveBeenCalledWith('valuesAsJson');
        expect(mockContext.sync).toHaveBeenCalledTimes(1);
        expect(consoleSpy).toHaveBeenCalledWith('B1 value type:', 'NotAvailable');
        expect(consoleSpy).toHaveBeenCalledWith('B1 fallback type:', fallback.basicType);
        expect(consoleSpy).toHaveBeenCalledWith('B1 fallback value:', fallback.basicValue);
        expect(mockRange.valuesAsJson).toEqual([[unavailableValue]]);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { type: 'String', basicValue: 'Sample text' },
    { type: 'LinkedEntity', basicValue: '#VALUE!', text: 'Microsoft Corporation' },
    { type: 'LocalImage', basicValue: '#VALUE!' },
    { type: 'Error', errorType: 'Busy', basicValue: '#BUSY!' },
    { type: 'Error', errorType: 'NotAvailable', basicValue: '#N/A' },
  ])('Excel: does not confuse $basicValue with an unavailable value type', async (cellValue) => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-error-values.yaml'),
      buttonId: 'inspect-unavailable-value',
      mockOptions: { rangeValuesAsJson: [[cellValue]] },
      assertions: ({ mockRange }) => {
        expect(consoleSpy).toHaveBeenCalledWith('B1 value type:', cellValue.type);
        expect(consoleSpy).toHaveBeenCalledWith(
          "B1's value type is supported. No unavailable-type fallback was returned."
        );
        expect(consoleSpy).toHaveBeenCalledTimes(2);
        expect(consoleSpy).not.toHaveBeenCalledWith('B1 fallback value:', expect.anything());
        expect(mockRange.valuesAsJson).toEqual([[cellValue]]);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each(['setup', 'set-busy-error', 'change-busy-error'])(
    'Excel: error values %s action executes without runtime errors',
    async (buttonId) => {
      await runExcelSnippetTest({
        snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-error-values.yaml'),
        buttonId,
        mockOptions: { rangeValuesAsJson: [[{ type: 'Error', errorType: 'Busy' }]] },
        assertions: ({ mockContext, mockRange, mockWorksheet }) => {
          expect(mockContext.sync).toHaveBeenCalled();
          if (buttonId === 'set-busy-error') {
            expect(mockRange.valuesAsJson).toEqual([[{ type: 'Error', errorType: 'Busy' }]]);
          } else if (buttonId === 'change-busy-error') {
            expect(mockWorksheet.getRange).toHaveBeenCalledWith('A1');
            expect(mockRange.values).toEqual([['Process unavailable.']]);
          } else {
            expect(mockRange.values).toEqual([['Ready', 'Sample text']]);
          }
          expect(consoleErrorSpy).not.toHaveBeenCalled();
        },
      });
    }
  );

  test.each([
    'setup',
    'set-range-font',
    'get-range-font',
    'set-fill-color',
    'set-number-format',
  ])('Excel: range formatting %s action executes without runtime errors', async (buttonId) => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '42-range', 'formatting.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'setup',
    'add-rows',
    'get-row-count',
    'get-first-row',
    'delete-rows',
  ])('Excel: manage table rows %s action executes without runtime errors', async (buttonId) => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '46-table', 'manage-table-rows.yaml'),
      buttonId,
    });

    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    'setup',
    'add-page-breaks',
    'list-page-breaks',
    'count-page-breaks',
    'get-first-page-break',
    'delete-first-page-break',
    'remove-page-breaks',
  ])('Excel: manage page breaks %s action executes without runtime errors', async (buttonId) => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '54-worksheet', 'manage-page-breaks.yaml'),
      buttonId,
      assertions: ({ mockContext, mockWorksheet, mockRange }) => {
        const horizontalBreaks = mockWorksheet.horizontalPageBreaks;
        const verticalBreaks = mockWorksheet.verticalPageBreaks;
        expect(mockContext.sync).toHaveBeenCalled();

        switch (buttonId) {
          case 'setup':
            expect(mockContext.workbook.worksheets.add).toHaveBeenCalledWith('Sample');
            expect(mockWorksheet.delete).toHaveBeenCalled();
            expect(mockRange.values).toHaveLength(41);
            expect(mockRange.values.every((row: unknown[]) => row.length === 8)).toBe(true);
            expect(mockRange.values[1]).toEqual(['Product 1', 'South', 110, 110, 110, 110, 440, 2000]);
            expect(mockWorksheet.pageLayout.setPrintArea).toHaveBeenCalledWith('A1:H41');
            expect(mockWorksheet.activate).toHaveBeenCalled();
            break;
          case 'add-page-breaks':
            expect(horizontalBreaks.add.mock.calls).toEqual([['A12'], ['A22']]);
            expect(mockWorksheet.getRange).toHaveBeenCalledWith('E1');
            expect(verticalBreaks.add).toHaveBeenCalledWith(mockRange);
            break;
          case 'list-page-breaks':
            expect(horizontalBreaks.load).toHaveBeenCalledWith('items/rowIndex, items/columnIndex');
            expect(verticalBreaks.load).toHaveBeenCalledWith('items/rowIndex, items/columnIndex');
            expect(consoleSpy).toHaveBeenCalledWith('Horizontal page breaks: 2');
            expect(consoleSpy).toHaveBeenCalledWith('Vertical page breaks: 1');
            expect(consoleSpy).toHaveBeenCalledWith('Horizontal break (zero-based indexes):', {
              rowIndex: 11, columnIndex: 0,
            });
            break;
          case 'count-page-breaks':
            expect(horizontalBreaks.getCount).toHaveBeenCalled();
            expect(verticalBreaks.getCount).toHaveBeenCalled();
            expect(consoleSpy).toHaveBeenCalledWith('Horizontal page breaks: 2');
            expect(consoleSpy).toHaveBeenCalledWith('Vertical page breaks: 1');
            break;
          case 'get-first-page-break':
            expect(horizontalBreaks.getItem).toHaveBeenCalledWith(0);
            expect(horizontalBreaks.items[0].getCellAfterBreak).toHaveBeenCalled();
            expect(horizontalBreaks.items[0].load).toHaveBeenCalledWith('rowIndex, columnIndex');
            expect(mockRange.load).toHaveBeenCalledWith('address');
            expect(consoleSpy).toHaveBeenCalledWith('First horizontal page break (zero-based indexes):', {
              rowIndex: 11, columnIndex: 0, cellAfterBreak: mockRange.address,
            });
            break;
          case 'delete-first-page-break':
            expect(horizontalBreaks.getItem).toHaveBeenCalledWith(0);
            expect(horizontalBreaks.items[0].delete).toHaveBeenCalled();
            expect(verticalBreaks.items[0].delete).not.toHaveBeenCalled();
            break;
          case 'remove-page-breaks':
            expect(horizontalBreaks.removePageBreaks).toHaveBeenCalled();
            expect(verticalBreaks.removePageBreaks).toHaveBeenCalled();
            break;
        }
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Excel: function reference setup prepares the Sample worksheet', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-function-references.yaml'),
      buttonId: 'setup',
      assertions: ({ mockContext, mockRange, mockWorksheet }) => {
        expect(mockContext.workbook.worksheets.getItemOrNullObject).toHaveBeenCalledWith('Sample');
        expect(mockWorksheet.delete).toHaveBeenCalled();
        expect(mockContext.workbook.worksheets.add).toHaveBeenCalledWith('Sample');
        expect(mockRange.values).toEqual([
          ['Entity', 'Purpose'],
          ['Create the reference here', 'Store and inspect a custom-function reference'],
        ]);
        expect(mockWorksheet.activate).toHaveBeenCalled();
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each(['get-first-page-break', 'delete-first-page-break'])(
    'Excel: manage page breaks %s reports an empty collection',
    async (buttonId) => {
      const consoleWarnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      await runExcelSnippetTest({
        snippetPath: path.join('samples', 'excel', '54-worksheet', 'manage-page-breaks.yaml'),
        buttonId,
        mockOptions: { horizontalPageBreakCount: 0 },
        assertions: ({ mockWorksheet }) => {
          expect(mockWorksheet.horizontalPageBreaks.getItem).not.toHaveBeenCalled();
          expect(consoleWarnSpy).toHaveBeenCalledWith(
            'No horizontal page breaks. Choose Add page breaks first.'
          );
          expect(consoleErrorSpy).not.toHaveBeenCalled();
        },
      });
    }
  );

  test('Excel: page layout add page break action executes without runtime errors', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '54-worksheet', 'worksheet-page-layout.yaml'),
      buttonId: 'setPageBreaks',
      assertions: ({ mockWorksheet }) => {
        expect(mockWorksheet.horizontalPageBreaks.add).toHaveBeenCalledWith('A21:E21');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Excel: creates a typed custom-function reference inside an entity', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-function-references.yaml'),
      buttonId: 'create-function-reference',
      assertions: ({ mockContext, mockRange, mockWorksheet }) => {
        expect(mockContext.workbook.worksheets.getItem).toHaveBeenCalledWith('Sample');
        expect(mockWorksheet.getRange).toHaveBeenCalledWith('A2');
        expect(mockRange.valuesAsJson).toEqual([[{
          type: 'Entity',
          text: 'Math value',
          properties: {
            Value: { type: 'Double', basicValue: 10 },
            Get27: {
              type: 'Function',
              functionType: 'JavaScriptReference',
              namespace: 'CONTOSO',
              id: 'GET27',
            },
          },
        }]]);
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Excel: reads the stored custom-function identity', async () => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-function-references.yaml'),
      buttonId: 'get-function-reference',
      mockOptions: {
        rangeValuesAsJson: [[{
          type: 'Entity',
          properties: {
            Get27: {
              type: 'Function',
              functionType: 'JavaScriptReference',
              namespace: 'CONTOSO',
              id: 'GET27',
            },
          },
        }]],
      },
      assertions: ({ mockRange }) => {
        expect(mockRange.load).toHaveBeenCalledWith('valuesAsJson');
        expect(consoleSpy).toHaveBeenCalledWith('Function type:', 'JavaScriptReference');
        expect(consoleSpy).toHaveBeenCalledWith('Custom-function namespace:', 'CONTOSO');
        expect(consoleSpy).toHaveBeenCalledWith('Custom-function ID:', 'GET27');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each<[unknown, string]>([
    [{ type: 'String', basicValue: 'Create the reference here' }, 'Create the function reference'],
    [{ type: 'Entity', properties: {} }, "doesn't contain a Get27 function reference"],
    [{ type: 'Entity', properties: { Get27: { type: 'Double', basicValue: 27 } } },
      "doesn't contain a Get27 function reference"],
  ])('Excel: reports an invalid function-reference cell (%#)', async (cellValue, message) => {
    await runExcelSnippetTest({
      snippetPath: path.join('samples', 'excel', '20-data-types', 'data-types-function-references.yaml'),
      buttonId: 'get-function-reference',
      mockOptions: { rangeValuesAsJson: [[cellValue]] },
    });

    expect(consoleErrorSpy).toHaveBeenCalledWith(expect.objectContaining({
      message: expect.stringContaining(message),
    }));
    expect(consoleSpy).not.toHaveBeenCalled();
  });
});

describe('Runtime Execution Tests - Word', () => {
  let consoleSpy: jest.SpyInstance;
  let consoleErrorSpy: jest.SpyInstance;

  beforeEach(() => {
    (global as any).Word = undefined;
    (global as any).Office = undefined;
    consoleSpy = jest.spyOn(console, 'log').mockImplementation(() => {});
    consoleErrorSpy = jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  test.each([
    ['LabelingEnabled', 'Sensitivity labeling is enabled.'],
    ['LabelingDisabled', 'Sensitivity labeling is disabled.'],
    ['LabelingPolicyNotFound', 'No sensitivity labeling policy was found.'],
    ['NoLicense', "The current user doesn't have a valid sensitivity labeling license."],
    ['FutureCapability', 'Unknown labeling capability: FutureCapability'],
  ])('Word: catalog status %s displays the expected message', async (labelingCapability, expectedMessage) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '99-preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-status',
      mockOptions: { labelingCapability },
      assertions: ({ mockContext }) => {
        expect(mockContext.sensitivityLabelsCatalog.load).toHaveBeenCalledWith('getLabelingCapability');
        expect(mockContext.sync).toHaveBeenCalledTimes(1);
        expect(consoleSpy).toHaveBeenCalledWith(expectedMessage);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { abacEnabled: true, isNullObject: false },
    { abacEnabled: false, isNullObject: false },
    { abacEnabled: true, isNullObject: true },
  ])('Word: getting a label handles ABAC $abacEnabled and null label $isNullObject', async ({
    abacEnabled, isNullObject,
  }) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '99-preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-document-label',
      mockOptions: {
        sensitivityLabelAbacEnabled: abacEnabled,
        sensitivityLabelIsNullObject: isNullObject,
      },
      assertions: ({ mockContext }) => {
        const getCurrentLabel = mockContext.document.sensitivityLabel.getCurrentOrNullObject;
        expect(getCurrentLabel).toHaveBeenCalledTimes(1);
        const currentLabel = getCurrentLabel.mock.results[0].value;
        expect(currentLabel.load).toHaveBeenCalledWith(
          'color,id,isAbacAttributesRequired,isAbacEnabled,isEnabled,name,order,protectionType,siteId,tooltip'
        );
        if (isNullObject) {
          expect(consoleSpy).toHaveBeenCalledWith("The document doesn't have a sensitivity label.");
        } else if (abacEnabled) {
          expect(currentLabel.load).toHaveBeenCalledWith('abacAttributeValues');
          expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining(
            'ABAC attribute values: Engineering (ID: engineering, order: 1, active: Yes), ' +
            'Finance (ID: finance, order: 2, active: No)'
          ));
        } else {
          expect(currentLabel.load).not.toHaveBeenCalledWith('abacAttributeValues');
          expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('ABAC attribute values: None'));
        }
        expect(mockContext.sync).toHaveBeenCalledTimes(abacEnabled && !isNullObject ? 2 : 1);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  describe('Word: sensitivity label attributes', () => {
    let consoleWarnSpy: jest.SpyInstance;

    beforeEach(() => {
      consoleWarnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    });

    function createAttributes(): MockSensitivityLabelAbacAttribute[] {
      return [{
        dataType: 'StringValue',
        displayName: 'Department',
        displayOrder: 1,
        isActive: true,
        isMultiValued: true,
        values: [
          { displayName: 'Finance', displayOrder: 2, id: 'finance', isActive: true },
          { displayName: 'Retired', displayOrder: 0, id: 'retired', isActive: false },
          { displayName: 'Engineering', displayOrder: 1, id: 'engineering', isActive: true },
        ],
      }];
    }

    function createFixture(options: WordMockOptions = {}) {
      const attributes = createAttributes();
      const { mockObject, mockContext } = createWordMock({
        labelingCapabilities: ['LabelingEnabled', 'AttributeBasedAccessControlEnabled'],
        sensitivityLabelAttributes: attributes,
        ...options,
      });
      const handlers = new Map<string, Function>();
      const document = createMockDocument(handlers, { 'label-id': 'sample-label' });
      Object.assign(global, { Word: mockObject, document });
      executeSnippetCode(loadSnippetByPath(
        path.join('samples', 'word', '99-preview-apis', 'manage-sensitivity-labels.yaml')
      ));
      return { attributes, mockContext, document, handlers };
    }

    test.each([
      ['BooleanValue', 'Boolean'],
      ['DateValue', 'Date'],
      ['NumberValue', 'Number'],
      ['StringValue', 'String'],
      ['Unknown', 'Unknown'],
      ['FutureValue', 'Unrecognized (FutureValue)'],
    ])('catalog describes %s attributes and preserves structured values', async (dataType, description) => {
      const attributes = createAttributes();
      attributes[0].dataType = dataType;
      const { mockContext, handlers } = createFixture({ sensitivityLabelAttributes: attributes });
      await clickButton(handlers, 'get-catalog-attributes');
      expect(mockContext.sensitivityLabelsCatalog.load).toHaveBeenCalledWith('getLabelingCapabilities');
      expect(mockContext.sensitivityLabelsCatalog.getAttributes).toHaveBeenCalledTimes(1);
      expect(mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleSpy).toHaveBeenCalledWith('ABAC attribute: Department', {
        dataType,
        dataTypeDescription: description,
        displayOrder: 1,
        isActive: true,
        isMultiValued: true,
        values: attributes[0].values,
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('catalog filters, orders, and replaces attribute controls on repeated retrieval', async () => {
      const attributes = createAttributes();
      attributes.push(
        { ...attributes[0], displayName: 'Inactive', isActive: false },
        { ...attributes[0], displayName: 'Location', displayOrder: 0, isMultiValued: false }
      );
      const { document, handlers } = createFixture({ sensitivityLabelAttributes: attributes });
      await clickButton(handlers, 'get-catalog-attributes');
      await clickButton(handlers, 'get-catalog-attributes');
      const controls = document.getElementById('abac-attributes').querySelectorAll('select');
      expect(controls.map(control => control.name)).toEqual(['Location', 'Department']);
      expect(controls.map(control => control.multiple)).toEqual([false, true]);
      expect(controls[0].options.map(option => option.value)).toEqual(['', 'engineering', 'finance']);
      expect(controls[1].options.map(option => option.value)).toEqual(['engineering', 'finance']);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('catalog clears stale controls when ABAC is no longer enabled', async () => {
      const { document, handlers, mockContext } = createFixture();
      await clickButton(handlers, 'get-catalog-attributes');
      mockContext.sensitivityLabelsCatalog.getLabelingCapabilities = ['LabelingEnabled'];
      await clickButton(handlers, 'get-catalog-attributes');
      expect(document.getElementById('abac-attributes').children).toHaveLength(0);
      expect(mockContext.sensitivityLabelsCatalog.getAttributes).toHaveBeenCalledTimes(1);
      expect(consoleWarnSpy).toHaveBeenCalledWith("ABAC attributes aren't enabled or available for the current user.");
    });

    test('catalog reports an empty attribute list', async () => {
      const { handlers } = createFixture({ sensitivityLabelAttributes: [] });
      await clickButton(handlers, 'get-catalog-attributes');
      expect(consoleSpy).toHaveBeenCalledWith('No ABAC attributes are available in the sensitivity label catalog.');
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('catalog surfaces API errors without leaving stale attribute controls', async () => {
      const { document, handlers, mockContext } = createFixture();
      await clickButton(handlers, 'get-catalog-attributes');
      const error = new Error('The sensitivity label catalog could not be retrieved.');
      mockContext.sensitivityLabelsCatalog.getAttributes.mockImplementationOnce(() => { throw error; });
      await clickButton(handlers, 'get-catalog-attributes');
      expect(document.getElementById('abac-attributes').children).toHaveLength(0);
      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
    });

    test.each([false, true])('applies selected attribute values (multiple: %s)', async (multiple) => {
      const { document, handlers, mockContext, attributes } = createFixture();
      await clickButton(handlers, 'get-catalog-attributes');
      const [control] = document.getElementById('abac-attributes').querySelectorAll('select');
      control.options[0].selected = true;
      control.options[1].selected = multiple;
      await clickButton(handlers, 'set-document-label-with-attributes');
      expect(mockContext.sensitivityLabelsCatalog.getAttributes).toHaveBeenCalledTimes(2);
      expect(mockContext.document.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('sample-label', {
        abacAttributes: [{
          ...attributes[0],
          values: attributes[0].values.filter(value => value.id === 'engineering' || (multiple && value.id === 'finance')),
        }],
      });
      expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label and ABAC attributes to the document.');
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['missing attribute', 'inactive attribute', 'inactive value', 'missing value', 'single-valued'])(
      'rejects stale selections: %s', async (policyChange) => {
        const { document, handlers, mockContext, attributes } = createFixture();
        await clickButton(handlers, 'get-catalog-attributes');
        const [control] = document.getElementById('abac-attributes').querySelectorAll('select');
        control.options.forEach(option => { option.selected = true; });
        if (policyChange === 'missing attribute') attributes.length = 0;
        if (policyChange === 'inactive attribute') attributes[0].isActive = false;
        if (policyChange === 'inactive value') attributes[0].values[0].isActive = false;
        if (policyChange === 'missing value') attributes[0].values.pop();
        if (policyChange === 'single-valued') attributes[0].isMultiValued = false;
        await clickButton(handlers, 'set-document-label-with-attributes');
        expect(mockContext.document.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
        expect(consoleWarnSpy).toHaveBeenCalledWith(
          'The attribute selections are no longer valid. Get catalog attributes and select values again.'
        );
      }
    );

    test.each(['missing label', 'missing controls', 'no selections', 'ABAC disabled'])(
      'does not apply attributes with %s', async (scenario) => {
        const { document, handlers, mockContext } = createFixture();
        if (scenario !== 'missing controls') await clickButton(handlers, 'get-catalog-attributes');
        if (scenario === 'missing label') document.getElementById('label-id').value = '';
        if (scenario === 'ABAC disabled') mockContext.sensitivityLabelsCatalog.getLabelingCapabilities = [];
        await clickButton(handlers, 'set-document-label-with-attributes');
        expect(mockContext.document.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
        expect(consoleWarnSpy).toHaveBeenCalledTimes(1);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      }
    );

    test('reports an unsuccessful label update', async () => {
      const { document, handlers } = createFixture({
        sensitivityLabelUpdateResult: { status: 'AbacAttributesNotAllowed' },
      });
      await clickButton(handlers, 'get-catalog-attributes');
      document.getElementById('abac-attributes').querySelectorAll('select')[0].options[0].selected = true;
      await clickButton(handlers, 'set-document-label-with-attributes');
      expect(consoleErrorSpy).toHaveBeenCalledWith(
        "The sensitivity label wasn't applied. Status: AbacAttributesNotAllowed"
      );
    });
  });

  test.each([
    { updateResult: 'Success', successful: false },
    {
      updateResult: {
        '@odata.type': 'Microsoft.WordServices.SensitivityLabelUpdateResult',
        status: 'Success',
      },
      successful: true,
    },
    { updateResult: 'DocumentReadOnly', successful: false },
    { updateResult: { status: 'DocumentReadOnly' }, successful: false },
    { updateResult: { unexpected: 'Success' }, successful: false },
    { updateResult: null, successful: false },
  ])('Word: setting a label handles update result $updateResult', async ({ updateResult, successful }) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '99-preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'set-document-label',
      elementValues: { 'label-id': 'sample-label' },
      mockOptions: { sensitivityLabelUpdateResult: updateResult },
      assertions: ({ mockContext }) => {
        expect(mockContext.document.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('sample-label');
        expect(mockContext.sync).toHaveBeenCalledTimes(1);
        if (successful) {
          expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label to the document.');
          expect(consoleErrorSpy).not.toHaveBeenCalled();
        } else {
          if (updateResult === null) {
            expect(consoleErrorSpy).toHaveBeenCalledWith(expect.any(TypeError));
          } else {
            const status = typeof updateResult === 'object' && 'status' in updateResult
              ? updateResult.status : undefined;
            expect(consoleErrorSpy).toHaveBeenCalledWith(
              `The sensitivity label wasn't applied. Status: ${status}`
            );
          }
          expect(consoleSpy).not.toHaveBeenCalled();
        }
      },
    });
  });

  test('Word: basic-api-call executes without runtime errors', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '01-basics', 'basic-api-call.yaml'),
      assertions: ({ mockContext, mockRange }) => {
        // Verify Word.run was called
        expect(mockContext).toBeDefined();

        // Verify range operations
        expect(mockContext.document.getSelection).toHaveBeenCalled();
        expect(mockRange.font.color).toBe('red');
        expect(mockRange.load).toHaveBeenCalledWith('text');
        expect(mockContext.sync).toHaveBeenCalled();

        // Verify console output
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('The selected text was'));

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  describe('Word: content control states (preview)', () => {
    const snippetPath = path.join('samples', 'word', '99-preview-apis', 'insert-and-change-content-controls.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers focused actions and recreates the tagged control during setup', async () => {
      expect([...buttonHandlers.keys()]).toEqual([
        'setup', 'set-warning-state', 'set-error-state', 'reset-state',
      ]);

      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.clear).toHaveBeenCalledTimes(2);
      expect(wordMock.mockBody.insertParagraph.mock.calls).toEqual([
        ['Project code: pending review.', 'Start'],
        ['Project code: pending review.', 'Start'],
      ]);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.insertContentControl).toHaveBeenCalledTimes(2);
      const sampleControl = wordMock.mockRange.contentControls.items[0];
      expect(sampleControl.tag).toBe('ContentControlStateSample');
      expect(sampleControl.title).toBe('Project code');
      expect(sampleControl.select).toHaveBeenCalledTimes(2);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      { buttonId: 'set-warning-state', state: 'Warning' },
      { buttonId: 'set-error-state', state: 'Error' },
      { buttonId: 'reset-state', state: null },
    ])('$buttonId targets the sample control', async ({ buttonId, state }) => {
      await clickButton(buttonHandlers, 'setup');
      consoleSpy.mockClear();

      await clickButton(buttonHandlers, buttonId);

      expect(wordMock.mockContext.document.contentControls.getByTag)
        .toHaveBeenCalledWith('ContentControlStateSample');
      const sampleControl = wordMock.mockRange.contentControls.items[0];
      if (state === null) {
        expect(sampleControl.resetState).toHaveBeenCalledTimes(1);
        expect(sampleControl.setState).not.toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith('Reset the sample content control state.');
      } else {
        expect(sampleControl.setState).toHaveBeenCalledWith(state);
        expect(sampleControl.resetState).not.toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith(`Set sample content control state to ${state}.`);
      }
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(3);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['set-warning-state', 'set-error-state', 'reset-state'])(
      '%s warns when the sample is absent instead of changing an unrelated control',
      async (buttonId) => {
        const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});

        await clickButton(buttonHandlers, buttonId);

        expect(wordMock.mockContext.document.contentControls.getByTag)
          .toHaveBeenCalledWith('ContentControlStateSample');
        const unrelatedControl = wordMock.mockRange.contentControls.items[0];
        expect(unrelatedControl.tag).toBe('RangeSampleSummary');
        expect(unrelatedControl.setState).not.toHaveBeenCalled();
        expect(unrelatedControl.resetState).not.toHaveBeenCalled();
        expect(warningSpy).toHaveBeenCalledWith('Run Set up to create the sample content control.');
        expect(consoleSpy).not.toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      }
    );

    test.each(['set-warning-state', 'set-error-state', 'reset-state'])(
      '%s reports a failed Word request without logging success',
      async (buttonId) => {
        await clickButton(buttonHandlers, 'setup');
        consoleSpy.mockClear();
        const error = new Error('The Word client does not support content control states.');
        wordMock.mockContext.sync.mockResolvedValueOnce(undefined).mockRejectedValueOnce(error);

        await clickButton(buttonHandlers, buttonId);

        expect(consoleErrorSpy).toHaveBeenCalledWith(error);
        expect(consoleSpy).not.toHaveBeenCalled();
      }
    );
  });

  describe('Word: comment events (preview)', () => {
    const snippetPath = path.join('samples', 'word', '99-preview-apis', 'comment-events.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;
    let warningSpy: jest.SpyInstance;

    beforeEach(() => {
      wordMock = createWordMock({ bookmarkNames: ['CommentEventsSample'] });
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('exposes only setup, event registration, and focused event triggers', () => {
      expect([...buttonHandlers.keys()]).toEqual([
        'setup', 'register-event-handlers', 'create-comment', 'edit-comment',
        'delete-comment', 'deregister-event-handlers',
      ]);
    });

    const commentEvents = [
      'onCommentAdded', 'onCommentChanged', 'onCommentDeleted', 'onCommentDeselected', 'onCommentSelected',
    ] as const;

    test.each(commentEvents)('%s waits for body tracking to synchronize before subscribing', async (eventName) => {
      let completeTracking: () => void;
      let notifyTrackingStarted: () => void;
      const trackingSync = new Promise<void>(resolve => { completeTracking = resolve; });
      const trackingStarted = new Promise<void>(resolve => { notifyTrackingStarted = resolve; });
      wordMock.mockBody.track.mockImplementation(() => {
        if (wordMock.mockBody.track.mock.calls.length === commentEvents.indexOf(eventName) + 1) {
          wordMock.mockContext.sync.mockImplementationOnce(() => {
            notifyTrackingStarted();
            return trackingSync;
          });
        }
      });

      const registration = clickButton(buttonHandlers, 'register-event-handlers');
      await trackingStarted;
      try {
        expect(wordMock.mockCommentEvents[eventName].add).not.toHaveBeenCalled();
      } finally {
        completeTracking();
        await registration;
      }

      expect(wordMock.mockCommentEvents[eventName].add).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('setup recreates the bookmarked paragraph and removes existing subscriptions', async () => {
      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'register-event-handlers');
      const handlers = Object.values(wordMock.mockCommentEvents).map(event => event.add.mock.results[0].value);

      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.clear).toHaveBeenCalledTimes(2);
      expect(wordMock.mockBody.insertParagraph.mock.calls).toEqual([
        ['The project launches on October 30.', 'Start'],
        ['The project launches on October 30.', 'Start'],
      ]);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.insertBookmark.mock.calls).toEqual([
        ['CommentEventsSample'], ['CommentEventsSample'],
      ]);
      handlers.forEach(handler => expect(handler.remove).toHaveBeenCalledTimes(1));
      expect(wordMock.mockBody.untrack).toHaveBeenCalledTimes(5);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('registering twice does not duplicate subscriptions, and handlers can be registered again after removal', async () => {
      await clickButton(buttonHandlers, 'register-event-handlers');
      await clickButton(buttonHandlers, 'register-event-handlers');

      const events = Object.values(wordMock.mockCommentEvents);
      events.forEach(event => expect(event.add).toHaveBeenCalledTimes(1));
      expect(wordMock.mockBody.track).toHaveBeenCalledTimes(5);
      expect(warningSpy).toHaveBeenCalledWith('Deregister the existing handlers before registering again.');
      const handlers = events.map(event => event.add.mock.results[0].value);

      await clickButton(buttonHandlers, 'deregister-event-handlers');
      await clickButton(buttonHandlers, 'deregister-event-handlers');

      expect(consoleSpy).toHaveBeenCalledWith('Number of event handlers to remove: 5');
      expect(consoleSpy).toHaveBeenCalledWith('Number of event handlers to remove: 0');
      handlers.forEach(handler => expect(handler.remove).toHaveBeenCalledTimes(1));
      expect(wordMock.mockBody.untrack).toHaveBeenCalledTimes(5);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(15);

      await clickButton(buttonHandlers, 'register-event-handlers');
      events.forEach(event => expect(event.add).toHaveBeenCalledTimes(2));
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      'CommentAdded', 'CommentChanged', 'CommentDeleted', 'CommentDeselected', 'CommentSelected',
    ] as const)('%s callbacks report structured event details without a Word request', async (type) => {
      await clickButton(buttonHandlers, 'register-event-handlers');
      consoleSpy.mockClear();
      wordMock.mockContext.sync.mockClear();
      const event = wordMock.mockCommentEvents[`on${type}`];
      const handler = event.add.mock.calls[0][0];

      await handler({
        type,
        source: 'Local',
        changeType: type === 'CommentChanged' ? 'edited' : 'none',
        commentDetails: [
          { id: 'comment-1', replyIds: ['reply-1'] },
          { id: 'comment-2', replyIds: [] },
        ],
      });

      expect(consoleSpy).toHaveBeenCalledWith(`${type} event. Source: Local.`);
      expect(consoleSpy).toHaveBeenCalledWith('Affected comment:', { id: 'comment-1', replyIds: ['reply-1'] });
      expect(consoleSpy).toHaveBeenCalledWith('Affected comment:', { id: 'comment-2', replyIds: [] });
      if (type === 'CommentChanged') {
        expect(consoleSpy).toHaveBeenCalledWith('Comment change: edited.');
        expect(consoleSpy).toHaveBeenCalledWith('The comment text was edited.');
      }
      expect(wordMock.mockContext.sync).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['resolved', 'reopened', 'replyAdded', 'replyDeleted', 'replyEdited'])(
      'changed callbacks preserve the %s change type and remote source',
      async (changeType) => {
        await clickButton(buttonHandlers, 'register-event-handlers');
        consoleSpy.mockClear();
        const handler = wordMock.mockCommentEvents.onCommentChanged.add.mock.calls[0][0];

        await handler({
          type: 'CommentChanged',
          source: 'Remote',
          changeType,
          commentDetails: [{ id: 'comment-1', replyIds: ['reply-1'] }],
        });

        expect(consoleSpy).toHaveBeenCalledWith(`Comment change: ${changeType}.`);
        expect(consoleSpy).toHaveBeenCalledWith('CommentChanged event. Source: Remote.');
        expect(consoleSpy).toHaveBeenCalledWith('A coauthor triggered this event.');
        expect(consoleSpy).not.toHaveBeenCalledWith('The comment text was edited.');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      }
    );

    test('failed registration reports the error and retains the handle for cleanup', async () => {
      const error = new Error('Comment event registration failed.');
      wordMock.mockContext.sync.mockResolvedValueOnce(undefined).mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, 'register-event-handlers');

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
      expect(wordMock.mockCommentEvents.onCommentChanged.add).not.toHaveBeenCalled();
      const handler = wordMock.mockCommentEvents.onCommentAdded.add.mock.results[0].value;

      await clickButton(buttonHandlers, 'deregister-event-handlers');

      expect(consoleSpy).toHaveBeenCalledWith('Number of event handlers to remove: 1');
      expect(handler.remove).toHaveBeenCalledTimes(1);
      expect(wordMock.mockBody.untrack).toHaveBeenCalledTimes(1);
    });

    test('failed body tracking prevents subscriptions and success messages', async () => {
      const error = new Error('Body tracking failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, 'register-event-handlers');

      Object.values(wordMock.mockCommentEvents).forEach(event => expect(event.add).not.toHaveBeenCalled());
      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });

    test('a failed deregistration stops setup before replacing the document', async () => {
      await clickButton(buttonHandlers, 'register-event-handlers');
      consoleSpy.mockClear();
      const error = new Error('Comment event removal failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, 'setup');

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(wordMock.mockBody.clear).not.toHaveBeenCalled();
      expect(consoleSpy).toHaveBeenCalledWith('Number of event handlers to remove: 5');
      expect(consoleSpy).not.toHaveBeenCalledWith('Removed comment event handlers.');
      expect(consoleSpy).not.toHaveBeenCalledWith('Created the sample paragraph. Register handlers before triggering events.');
      await clickButton(buttonHandlers, 'register-event-handlers');
      expect(warningSpy).toHaveBeenCalledWith('Deregister the existing handlers before registering again.');
      Object.values(wordMock.mockCommentEvents).forEach(event => expect(event.add).toHaveBeenCalledTimes(1));
    });

    test('creation targets the bookmarked paragraph and guards against duplicate comments', async () => {
      await clickButton(buttonHandlers, 'create-comment');

      expect(warningSpy).toHaveBeenCalledWith('The sample paragraph already has a comment. Edit or delete it first.');
      expect(wordMock.mockRange.insertComment).not.toHaveBeenCalled();

      wordMock.mockComment.isNullObject = true;
      await clickButton(buttonHandlers, 'create-comment');

      expect(wordMock.mockContext.document.getBookmarkRangeOrNullObject).toHaveBeenCalledWith('CommentEventsSample');
      expect(wordMock.mockRange.insertComment).toHaveBeenCalledWith('Please verify the launch date.');
      expect(wordMock.mockContext.document.getSelection).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('editing switches comment text on each click and deleting targets the same scoped comment', async () => {
      await clickButton(buttonHandlers, 'edit-comment');
      expect(wordMock.mockComment.load).toHaveBeenCalledWith('content,resolved');
      expect(wordMock.mockComment.content).toBe('The launch date is confirmed.');

      await clickButton(buttonHandlers, 'edit-comment');
      expect(wordMock.mockComment.content).toBe('Please verify the launch date.');

      await clickButton(buttonHandlers, 'delete-comment');
      expect(wordMock.mockComment.delete).toHaveBeenCalledTimes(1);
      expect(wordMock.mockRange.getComments).toHaveBeenCalledTimes(3);
      expect(wordMock.mockContext.document.getSelection).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['create-comment', 'edit-comment', 'delete-comment'])(
      '%s warns when the sample bookmark is missing',
      async (buttonId) => {
        wordMock.mockContext.document.getBookmarkRangeOrNullObject.mockReturnValueOnce({
          isNullObject: true, load: jest.fn(),
        });

        await clickButton(buttonHandlers, buttonId);

        expect(warningSpy).toHaveBeenCalledWith('Run Set up to create the sample paragraph.');
        expect(wordMock.mockRange.getComments).not.toHaveBeenCalled();
        expect(wordMock.mockRange.insertComment).not.toHaveBeenCalled();
        expect(wordMock.mockComment.content).toBe('Please verify the launch date.');
        expect(wordMock.mockComment.delete).not.toHaveBeenCalled();
        expect(consoleSpy).not.toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      }
    );

    test.each([
      ['edit-comment', 'editing'],
      ['delete-comment', 'deleting'],
    ])('%s warns when the scoped comment is absent', async (buttonId, action) => {
      wordMock.mockComment.isNullObject = true;

      await clickButton(buttonHandlers, buttonId);

      expect(warningSpy).toHaveBeenCalledWith(`Create the sample comment before ${action} it.`);
      expect(wordMock.mockComment.content).toBe('Please verify the launch date.');
      expect(wordMock.mockComment.delete).not.toHaveBeenCalled();
      expect(consoleSpy).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('editing a resolved comment warns instead of attempting a change', async () => {
      wordMock.mockComment.resolved = true;

      await clickButton(buttonHandlers, 'edit-comment');

      expect(warningSpy).toHaveBeenCalledWith('Reopen the sample comment in Word before editing it.');
      expect(wordMock.mockComment.content).toBe('Please verify the launch date.');
      expect(consoleSpy).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['create-comment', 'edit-comment', 'delete-comment'])(
      '%s reports a failed mutation without logging success',
      async (buttonId) => {
        wordMock.mockComment.isNullObject = buttonId === 'create-comment';
        const error = new Error('Comment operation failed.');
        wordMock.mockContext.sync.mockResolvedValueOnce(undefined).mockResolvedValueOnce(undefined).mockRejectedValueOnce(error);

        await clickButton(buttonHandlers, buttonId);

        expect(consoleErrorSpy).toHaveBeenCalledWith(error);
        expect(consoleSpy).not.toHaveBeenCalled();
      }
    );
  });

  test.each([true, false])('Word: close document window checks desktop support (%s)', async (supported) => {
    const isSetSupported = jest.fn(() => supported);
    (global as any).Office = { context: { requirements: { isSetSupported } } };

    const { mockContext } = await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'close-document-window.yaml'),
      buttonId: 'close-with-save-prompt',
    });

    expect(isSetSupported).toHaveBeenCalledWith('WordApiDesktop', '1.4');
    if (supported) {
      expect(mockContext.document.activeWindow.close).toHaveBeenCalledWith({
        saveChanges: 'PromptToSaveChanges',
      });
      expect(mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith('About to close the document window...');
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    } else {
      expect(mockContext.document.activeWindow.close).not.toHaveBeenCalled();
      expect(mockContext.sync).not.toHaveBeenCalled();
      expect(consoleSpy).not.toHaveBeenCalled();
      expect(consoleErrorSpy).toHaveBeenCalledWith('This sample requires WordApiDesktop 1.4 or later.');
    }
  });

  test('Word: close document window reports a failed close request', async () => {
    const { mockObject, mockContext } = createWordMock();
    const error = new Error('The document window could not be closed.');
    mockContext.sync.mockRejectedValueOnce(error);
    (global as any).Office = { context: { requirements: { isSetSupported: jest.fn(() => true) } } };
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '50-document', 'close-document-window.yaml')));

    await clickButton(buttonHandlers, 'close-with-save-prompt');

    expect(mockContext.document.activeWindow.close).toHaveBeenCalledWith({
      saveChanges: 'PromptToSaveChanges',
    });
    expect(consoleErrorSpy).toHaveBeenCalledWith(error);
  });

  test('Word: basic-common-api-call executes without runtime errors', async () => {
    await runCommonApiSnippetTest({
      snippetPath: path.join('samples', 'word', '01-basics', 'basic-common-api-call.yaml'),
      assertions: ({ Office }) => {
        // Verify Common API was called
        expect(Office.context.document.getSelectedDataAsync).toHaveBeenCalled();

        // Verify console output
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('The selected data is'));

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'setup',
    'get-list-string',
    'get-sibling-index',
    'get-ancestor',
    'get-ancestor-or-null',
    'get-descendants',
    'set-level',
  ])('Word: manage list items %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '20-lists', 'manage-list-items.yaml'),
      buttonId,
      assertions: ({ mockContext, mockBody, mockParagraph }) => {
        const list = mockBody.lists.getFirst();
        const listItem = mockParagraph.listItem;
        if (buttonId === 'setup') {
          expect(mockBody.clear).toHaveBeenCalled();
          expect(mockBody.insertParagraph).toHaveBeenCalledWith('Design', 'Start');
          expect(mockParagraph.startNewList).toHaveBeenCalled();
          expect(list.insertParagraph.mock.calls).toEqual([
            ['Draft', 'End'], ['Review', 'End'], ['Publish', 'End'],
          ]);
          expect(list.setLevelNumbering.mock.calls).toEqual([
            [0, 'Arabic'], [1, 'LowerLetter'], [2, 'LowerRoman'],
          ]);
        } else if (buttonId === 'get-list-string') {
          expect(list.paragraphs.getLast).toHaveBeenCalled();
          expect(listItem.load).toHaveBeenCalledWith('listString');
          expect(consoleSpy).toHaveBeenCalledWith('Last list item marker: b.');
        } else if (buttonId === 'get-sibling-index') {
          expect(list.paragraphs.getLast).toHaveBeenCalled();
          expect(listItem.load).toHaveBeenCalledWith('siblingIndex');
          expect(consoleSpy).toHaveBeenCalledWith('Last list item sibling index: 1');
        } else if (buttonId === 'get-ancestor') {
          expect(listItem.getAncestor).toHaveBeenCalledWith(true);
          expect(mockParagraph.load).toHaveBeenCalledWith('text');
          expect(consoleSpy).toHaveBeenCalledWith('Parent of the last list item: Mock paragraph');
        } else if (buttonId === 'get-ancestor-or-null') {
          expect(listItem.getAncestorOrNullObject).toHaveBeenCalledWith();
          expect(consoleSpy).toHaveBeenCalledWith(
            'The first list item has no ancestor because it is at the top level.'
          );
        } else if (buttonId === 'get-descendants') {
          expect(listItem.getDescendants.mock.calls).toEqual([[true], [false]]);
          expect(list.paragraphs.load).toHaveBeenCalledWith('items/text');
          expect(consoleSpy).toHaveBeenCalledWith('Direct children (2):');
          expect(consoleSpy).toHaveBeenCalledWith('All descendants (2):');
          expect(consoleSpy).toHaveBeenCalledWith('- Mock paragraph');
        } else {
          expect(listItem.level).toBe(2);
        }
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([false, true])('Word: optional list ancestor handles isNullObject=%s', async (isNullObject) => {
    const { mockObject, mockContext, mockParagraph } = createWordMock();
    const ancestor = { isNullObject, text: 'Design', load: jest.fn() };
    mockParagraph.listItem.getAncestorOrNullObject.mockReturnValue(ancestor);
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '20-lists', 'manage-list-items.yaml')));

    await clickButton(buttonHandlers, 'get-ancestor-or-null');

    expect(ancestor.load).toHaveBeenCalledWith('text');
    expect(mockContext.sync).toHaveBeenCalled();
    expect(consoleSpy).toHaveBeenCalledWith(isNullObject
      ? 'The first list item has no ancestor because it is at the top level.'
      : 'Ancestor of the first list item: Design');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([true, false])('Word: get break properties handles break availability (%s)', async (hasBreak) => {
    const { mockObject, mockPages, mockBreaks, mockBreak, mockRange } = createWordMock({ selectionText: '\f' });
    if (!hasBreak) {
      mockBreaks.items.splice(0);
    }
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '36-pages', 'inspect-document-breaks.yaml')));

    await clickButton(buttonHandlers, 'get-break-properties');

    expect(mockPages.load).toHaveBeenCalledWith('items');
    mockPages.items.forEach(page => {
      expect(page.breaks.load).toHaveBeenCalledWith('items');
    });
    if (hasBreak) {
      expect(mockBreak.load).toHaveBeenCalledWith('pageIndex');
      expect(mockRange.load).toHaveBeenCalledWith('text');
      expect(consoleSpy.mock.calls).toEqual([
        ['Breaks found: 1'],
        ['Break 1 properties:', { pageIndex: 1, rangeText: '\f' }],
      ]);
    } else {
      expect(mockBreak.load).not.toHaveBeenCalled();
      expect(consoleSpy.mock.calls).toEqual([['Breaks found: 0']]);
    }
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Word: get document breaks executes without runtime errors', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '36-pages', 'inspect-document-breaks.yaml'),
      buttonId: 'get-breaks',
      assertions: ({ mockContext }) => {
        const breaks = mockContext.document.activeWindow.activePane.pages.items[0].breaks;
        expect(breaks.load).toHaveBeenCalledWith('items/pageIndex');
        expect(consoleSpy).toHaveBeenCalledWith('Breaks found: 1');
        expect(consoleSpy).toHaveBeenCalledWith('Break on page 1.');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { label: 'a page break character', rangeText: '\f', escapedText: '"\\f"' },
    { label: 'an empty range', rangeText: '', escapedText: '""' },
    { label: 'text with a newline', rangeText: 'First line\nSecond line', escapedText: '"First line\\nSecond line"' },
  ])('Word: get break ranges displays $label', async ({ rangeText, escapedText }) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '36-pages', 'inspect-document-breaks.yaml'),
      buttonId: 'get-break-ranges',
      mockOptions: { selectionText: rangeText },
      assertions: ({ mockContext, mockRange }) => {
        const pages = mockContext.document.activeWindow.activePane.pages;
        expect(pages.load).toHaveBeenCalledWith('items');
        expect(pages.items[0].breaks.load).toHaveBeenCalledWith('items');
        expect(mockRange.load).toHaveBeenCalledWith('text');
        expect(consoleSpy.mock.calls).toEqual([
          ['Break ranges found: 1'],
          [`Break 1 range text (escaped): ${escapedText}`],
        ]);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: document breaks setup creates repeatable sample content', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '36-pages', 'inspect-document-breaks.yaml'),
      buttonId: 'setup',
      assertions: ({ mockBody, mockContext }) => {
        expect(mockBody.insertText).toHaveBeenCalledWith(
          'Page one: Content before the first break.', 'Replace'
        );
        expect(mockBody.insertBreak.mock.calls).toEqual([['Page', 'End'], ['Page', 'End']]);
        expect(mockBody.insertParagraph.mock.calls).toEqual([
          ['Page two: Content between the breaks.', 'End'],
          ['Page three: Content after the second break.', 'End'],
        ]);
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'setup',
    'get-pages-selected-range',
    'get-pages-enclosing-viewport',
    'get-all-pages',
    'get-page-dimensions',
    'get-next-page',
    'get-page-data',
    'get-all-panes',
    'get-all-windows',
  ])('Word: pages %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '36-pages', 'get-pages.yaml'),
      buttonId,
      assertions: ({ mockContext, mockBody, mockRange }) => {
        const pages = mockContext.document.activeWindow.activePane.pages;
        if (buttonId === 'setup') {
          expect(mockBody.insertText).toHaveBeenCalledWith(
            'Page one: Introduction to the page sample.', 'Replace'
          );
          expect(mockBody.insertBreak).toHaveBeenCalledTimes(2);
          expect(mockRange.select).toHaveBeenCalled();
        } else if (buttonId === 'get-page-dimensions') {
          expect(pages.items[0].load).toHaveBeenCalledWith('index,height,width');
          expect(consoleSpy).toHaveBeenCalledWith('First page properties:', {
            index: 1, heightInPoints: 792, widthInPoints: 612,
          });
        } else if (buttonId === 'get-next-page') {
          expect(pages.items[0].getNext).toHaveBeenCalled();
          expect(consoleSpy).toHaveBeenCalledWith('Next page index: 2');
        } else if (buttonId === 'get-page-data') {
          expect(pages.items[0].toJSON).toHaveBeenCalled();
          expect(consoleSpy).toHaveBeenCalledWith('First page data:', {
            index: 1, height: 792, width: 612,
          });
        }
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([true, false])('Word: third-paragraph pages handles paragraph availability (%s)', async (hasThirdParagraph) => {
    const { mockObject, mockParagraphs, mockParagraph } = createWordMock();
    if (hasThirdParagraph) {
      mockParagraphs.items.push({ ...mockParagraph });
    }
    const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '36-pages', 'get-pages.yaml')));

    await clickButton(buttonHandlers, 'get-pages-third-paragraph');

    if (hasThirdParagraph) {
      expect(consoleSpy).toHaveBeenCalledWith('Pages containing the third paragraph: 2');
      expect(warningSpy).not.toHaveBeenCalled();
    } else {
      expect(warningSpy).toHaveBeenCalledWith('Run Set up to create at least three paragraphs.');
    }
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Word: next page warns instead of calling getNext on a single-page document', async () => {
    const { mockObject, mockPages, mockPage } = createWordMock();
    mockPages.items.splice(1);
    const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '36-pages', 'get-pages.yaml')));

    await clickButton(buttonHandlers, 'get-next-page');

    expect(mockPage.getNext).not.toHaveBeenCalled();
    expect(warningSpy).toHaveBeenCalledWith('Run Set up to create multiple pages before getting the next page.');
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['setup', 'iterate-pages'])('Word: page iteration %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '36-pages', 'iterate-pages.yaml'),
      buttonId,
      assertions: ({ mockContext, mockBody }) => {
        const pages = mockContext.document.activeWindow.activePane.pages;
        if (buttonId === 'setup') {
          expect(mockBody.insertText).toHaveBeenCalledWith(
            'Page one: Introduction to page iteration.', 'Replace'
          );
          expect(mockBody.insertBreak).toHaveBeenCalledTimes(2);
        } else {
          expect(pages.getFirstOrNullObject).toHaveBeenCalled();
          expect(pages.items[0].getNextOrNullObject).toHaveBeenCalledTimes(1);
          expect(pages.items[1].getNextOrNullObject).toHaveBeenCalledTimes(1);
          expect(consoleSpy).toHaveBeenCalledWith('Reached the end of the pages in the active pane.');
        }
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  describe('Word: paragraph containers', () => {
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      wordMock.mockContext.document.contentControls.items[0].tag = 'ParagraphContainerSample';
      buttonHandlers = new Map<string, Function>();
      Object.assign(global, { Word: wordMock.mockObject, document: createMockDocument(buttonHandlers) });
      executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '25-paragraph', 'inspect-paragraph-containers.yaml')));
    });

    test('repeated setup replaces the body and creates the controlled paragraph and table', async () => {
      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.clear).toHaveBeenCalledTimes(2);
      expect(wordMock.mockBody.insertTable).toHaveBeenNthCalledWith(
        1, 2, 2, 'End', [['Task', 'Status'], ['Review', 'Ready']]
      );
      expect(wordMock.mockBody.insertTable).toHaveBeenCalledTimes(2);
      expect(wordMock.mockContext.document.contentControls.items[0]).toMatchObject({
        title: 'Paragraph container sample', tag: 'ParagraphContainerSample',
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      ['get-parent-body', 'Parent body text: Mock cell text', undefined],
      ['get-parent-control', 'Parent content control:', { title: 'Project summary', tag: 'ParagraphContainerSample' }],
      ['get-parent-table', 'Parent table:', { rowCount: 2, values: [['Task', 'Status'], ['Review', 'Ready']] }],
      ['get-parent-cell', 'Parent cell:', { rowIndex: 1, cellIndex: 0, value: 'North' }],
    ] as const)('%s reads and labels the containing object after synchronization', async (buttonId, label, properties) => {
      await clickButton(buttonHandlers, buttonId);

      if (properties) {
        expect(consoleSpy).toHaveBeenCalledWith(label, properties);
      } else {
        expect(consoleSpy).toHaveBeenCalledWith(label);
      }
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(wordMock.mockContext.sync.mock.invocationCallOrder[0]).toBeLessThan(consoleSpy.mock.invocationCallOrder[0]);
      if (buttonId === 'get-parent-control') {
        expect(wordMock.mockContext.document.contentControls.getByTag).toHaveBeenCalledWith('ParagraphContainerSample');
      } else {
        expect(wordMock.mockBody.tables.getFirst().getCell).toHaveBeenCalledWith(0, 0);
      }
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      ['check-parent-control', 'parentContentControlOrNullObject', 'title', { title: 'Sample control' },
        'The first paragraph is not inside a content control.', 'Parent content control title: Sample control'],
      ['check-parent-table', 'parentTableOrNullObject', 'rowCount', { rowCount: 2 },
        'The first paragraph is not inside a table.', 'Parent table rows: 2'],
      ['check-parent-cell', 'parentTableCellOrNullObject', 'value', { value: 'Sample cell' },
        'The first paragraph is not inside a table cell.', 'Parent cell text: Sample cell'],
    ] as const)('%s handles both absent and present containers', async (buttonId, property, loadPath, values, missing, present) => {
      for (const isNullObject of [true, false]) {
        const container = {
          isNullObject,
          load: jest.fn(),
        };
        for (const [name, value] of Object.entries(values)) {
          Object.defineProperty(container, name, {
            get: () => {
              expect(isNullObject).toBe(false);
              expect(wordMock.mockContext.sync).toHaveBeenCalled();
              return value;
            },
          });
        }
        Object.assign(wordMock.mockParagraph, { [property]: container });
        await clickButton(buttonHandlers, buttonId);
        expect(container.load).toHaveBeenCalledWith(loadPath);
        expect(consoleSpy).toHaveBeenLastCalledWith(isNullObject ? missing : present);
      }
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('compares distinct body and cell paragraphs and the last paragraph', async () => {
      const { mockBody, mockParagraph, mockContext } = wordMock;
      const cellBody = mockBody.tables.getFirst().getCell().body;
      cellBody.paragraphs.getFirst.mockReturnValue({ ...mockParagraph, tableNestingLevel: 1 });
      mockBody.paragraphs.getLast.mockReturnValue({ ...mockParagraph, isLastParagraph: true });

      await clickButton(buttonHandlers, 'get-table-nesting');
      await clickButton(buttonHandlers, 'check-last-paragraph');

      expect(consoleSpy).toHaveBeenCalledWith('Table nesting levels (0 means outside a table):', {
        bodyParagraph: 0, cellParagraph: 1,
      });
      expect(consoleSpy).toHaveBeenCalledWith('Last paragraph in parent body:', {
        firstParagraph: false, lastParagraph: true,
      });
      expect(mockParagraph.load).toHaveBeenCalledWith('tableNestingLevel');
      expect(mockParagraph.load).toHaveBeenCalledWith('isLastParagraph');
      expect(mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('reports failed requests without logging container properties', async () => {
      const error = new Error('Cannot read the paragraph container.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);
      await clickButton(buttonHandlers, 'get-parent-table');
      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: paragraph layout (desktop)', () => {
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      buttonHandlers = new Map<string, Function>();
      Object.assign(global, { Word: wordMock.mockObject, document: createMockDocument(buttonHandlers) });
      executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '25-paragraph', 'adjust-paragraph-layout-desktop.yaml')));
    });

    test.each([
      ['indent-paragraph', 'indent', []],
      ['outdent-paragraph', 'outdent', []],
      ['indent-characters', 'indentCharacterWidth', [10]],
      ['indent-first-line', 'indentFirstLineCharacterWidth', [2]],
      ['indent-tabs', 'tabIndent', [2]],
      ['set-hanging-indent', 'tabHangingIndent', [1]],
      ['open-spacing', 'openUp', []],
      ['close-spacing', 'closeUp', []],
      ['toggle-spacing', 'openOrCloseUp', []],
      ['single-space', 'space1', []],
      ['one-and-half-space', 'space1Pt5', []],
      ['double-space', 'space2', []],
      ['reset-formatting', 'reset', []],
    ] as const)('%s invokes the corresponding paragraph operation', async (buttonId, method, args) => {
      await clickButton(buttonHandlers, buttonId);

      const operation = wordMock.mockParagraph[method];
      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalled();
      expect(operation.mock.calls).toEqual([args]);
      expect(operation.mock.invocationCallOrder[0]).toBeLessThan(wordMock.mockContext.sync.mock.invocationCallOrder[0]);
      expect(wordMock.mockContext.sync.mock.invocationCallOrder[0]).toBeLessThan(consoleSpy.mock.invocationCallOrder[0]);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('repeated setup replaces sample content and restores the initial layout', async () => {
      await clickButton(buttonHandlers, 'setup');
      wordMock.mockParagraph.leftIndent = 72;
      wordMock.mockParagraph.lineSpacing = 24;
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.clear).toHaveBeenCalledTimes(2);
      expect(wordMock.mockBody.insertParagraph).toHaveBeenCalledTimes(4);
      expect(wordMock.mockParagraph).toMatchObject({
        styleBuiltIn: 'Normal', leftIndent: 0, rightIndent: 0, firstLineIndent: 0,
        lineSpacing: 12, spaceBefore: 0, spaceAfter: 0,
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('gets layout values separately from mutations', async () => {
      await clickButton(buttonHandlers, 'get-layout');
      expect(wordMock.mockParagraph.load).toHaveBeenCalledWith('leftIndent,firstLineIndent,lineSpacing,spaceBefore,style');
      expect(consoleSpy).toHaveBeenCalledWith("First paragraph's layout (measurements in points):", {
        leftIndent: 0, firstLineIndent: 0, lineSpacing: 12, spaceBefore: 0, style: '',
      });
      expect(wordMock.mockParagraph.reset).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('reports failed requests without logging success', async () => {
      const error = new Error('Paragraph layout operation failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);
      await clickButton(buttonHandlers, 'double-space');
      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  test('Word: outline level can be set, inspected, and reset by setup', async () => {
    const { mockObject, mockParagraph } = createWordMock();
    const buttonHandlers = new Map<string, Function>();
    Object.assign(global, { Word: mockObject, document: createMockDocument(buttonHandlers) });
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '25-paragraph', 'paragraph-properties.yaml')));

    await clickButton(buttonHandlers, 'set-outline-level');
    expect(mockParagraph.outlineLevel).toBe(1);
    await clickButton(buttonHandlers, 'get-formatting');
    expect(consoleSpy).toHaveBeenCalledWith('Paragraph:', expect.objectContaining({ outlineLevel: 1 }));
    await clickButton(buttonHandlers, 'setup');
    expect(mockParagraph.outlineLevel).toBe(10);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  const rangeScenarios = [
    ['15-images', 'insert-and-inspect-floating-pictures-desktop.yaml', ['setup', 'insert-picture', 'get-shapes']],
    ['25-paragraph', 'basic-paragraph-operations.yaml', [
      'setup', 'get-paragraph', 'get-next', 'get-previous', 'check-next', 'check-previous',
      'get-sentences', 'clear-paragraph', 'delete-paragraph',
    ]],
    ['25-paragraph', 'insert-and-read-paragraph-markup.yaml', [
      'setup', 'insert-html', 'insert-ooxml', 'get-html', 'get-ooxml',
    ]],
    ['25-paragraph', 'paragraph-properties.yaml', [
      'setup', 'indent', 'indent-first-line', 'indent-right', 'spacing', 'space-before',
      'space-after', 'line-unit-spacing-after', 'line-unit-spacing-before', 'align', 'get-formatting',
    ]],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', [
      'setup', 'set-language', 'set-east-asian-language', 'set-other-language',
      'reset-language-detection', 'detect-language', 'disable-proofing',
      'reset-spelling', 'reset-grammar', 'get-proofing',
    ]],
    ['28-formatting', 'apply-character-layout-desktop.yaml', [
      'setup', 'set-width', 'combine-characters', 'fit-text', 'set-horizontal-in-vertical',
      'set-two-lines', 'get-layout',
    ]],
    ['28-formatting', 'convert-japanese-kana-desktop.yaml', ['setup', 'set-kana', 'get-kana']],
    ['28-formatting', 'character-formatting-and-case-desktop.yaml', ['setup', 'get-formatting', 'set-case', 'show-marks']],
    ['28-formatting', 'range-borders-and-shading-desktop.yaml', [
      'setup', 'set-borders', 'get-borders', 'set-shading', 'get-shading',
    ]],
    ['35-ranges', 'basic-range-operations.yaml', [
      'setup', 'get-range', 'replace-text', 'insert-paragraph', 'insert-break',
      'search-range', 'set-style', 'clear-range', 'delete-range',
    ]],
    ['35-ranges', 'compare-location.yaml', [
      'setup', 'compare', 'compare-to-selection', 'expand-ranges', 'expand-ranges-safely',
      'intersect-ranges', 'intersect-ranges-safely',
    ]],
    ['35-ranges', 'split-words-of-first-paragraph.yaml', [
      'setup', 'highlight', 'get-next-sentence', 'get-next-sentence-safely',
    ]],
    ['35-ranges', 'scroll-to-range.yaml', [
      'setup', 'scroll', 'scroll-end', 'highlight-range', 'remove-highlight',
    ]],
    ['35-ranges', 'insert-and-read-formatted-content.yaml', [
      'setup', 'insert-html', 'insert-ooxml', 'insert-file', 'get-html', 'get-ooxml',
    ]],
    ['35-ranges', 'manage-range-bookmarks.yaml', [
      'setup', 'insert-bookmark', 'get-bookmark-names', 'get-bookmarks',
      'set-bookmark-start', 'set-bookmark-end', 'copy-bookmark', 'select-bookmark',
      'check-bookmark',
    ]],
    ['35-ranges', 'inspect-range-structure.yaml', [
      'setup', 'get-controls', 'get-fields', 'get-pictures', 'get-lists', 'insert-table',
      'get-tables', 'get-parent-table', 'get-parent-cell', 'check-parent-table',
      'check-parent-cell', 'set-hyperlink', 'get-hyperlink-ranges',
    ]],
    ['35-ranges', 'inspect-and-adjust-range-boundaries-desktop.yaml', [
      'setup', 'get-position', 'move-start', 'move-end',
    ]],
    ['35-ranges', 'inspect-range-layout-desktop.yaml', [
      'setup', 'get-sections', 'get-frames', 'get-hyperlinks',
    ]],
    ['35-ranges', 'manage-range-editing-permissions-desktop.yaml', ['setup', 'add-editor', 'get-editors']],
    ['50-document', 'manage-footnotes.yaml', ['setup', 'insert-endnote', 'get-endnotes']],
    ['50-document', 'manage-tracked-changes.yaml', ['get-range-tracked-changes', 'get-range-revisions']],
    ['25-paragraph', 'get-paragraph-on-insertion-point.yaml', ['setup', 'get-paragraph', 'get-sentences']],
    ['05-coauthoring', 'manage-coauthoring-conflicts.yaml', ['get-range-conflicts']],
    ['99-preview-apis', 'read-range-underline.yaml', ['setup', 'get-underline']],
  ] as const;

  test.each(rangeScenarios.flatMap(([group, file, buttons]) =>
    buttons.map(buttonId => ({ group, file, buttonId }))
  ))('Word: $file $buttonId action executes without runtime errors', async ({ group, file, buttonId }) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', group, file),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(consoleErrorSpy).not.toHaveBeenCalled();
        expect(mockContext.sync).toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'get-paragraph', expect.stringContaining('First paragraph: ')],
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'check-next', 'There is no paragraph after the last paragraph.'],
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'check-previous', 'There is no paragraph before the first paragraph.'],
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'get-next', expect.stringContaining('Next paragraph: ')],
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'get-previous', expect.stringContaining('Previous paragraph: ')],
    ['25-paragraph', 'basic-paragraph-operations.yaml', 'get-sentences', 'Sentences found: 1'],
    ['25-paragraph', 'insert-and-read-paragraph-markup.yaml', 'get-html', 'Paragraph HTML: <p>Mock paragraph</p>'],
    ['25-paragraph', 'insert-and-read-paragraph-markup.yaml', 'get-ooxml', 'Paragraph OOXML: <w:p>Mock paragraph</w:p>'],
    ['05-coauthoring', 'manage-coauthors.yaml', 'get-coauthoring-status', 'Can coauthor: true'],
    ['05-coauthoring', 'manage-coauthors.yaml', 'get-coauthoring-status', 'Can merge: true'],
    ['05-coauthoring', 'manage-coauthors.yaml', 'get-coauthoring-status', 'Pending updates: false'],
    ['05-coauthoring', 'manage-coauthors.yaml', 'get-my-info', expect.stringMatching(/^Current user: .+$/)],
    ['05-coauthoring', 'manage-coauthoring-conflicts.yaml', 'get-range-conflicts', 'Conflicts in the selection: 1'],
    ['05-coauthoring', 'manage-coauthoring-conflicts.yaml', 'get-range-conflicts', expect.stringMatching(/^Conflict type: .+$/)],
    ['25-paragraph', 'get-paragraph-on-insertion-point.yaml', 'get-paragraph', expect.stringContaining('The first paragraph of the selected text: ')],
    ['25-paragraph', 'get-paragraph-on-insertion-point.yaml', 'get-sentences', 'Sentences from the current sentence to the paragraph end:'],
    ['35-ranges', 'basic-range-operations.yaml', 'search-range', 'Matches found: 1'],
    ['35-ranges', 'compare-location.yaml', 'expand-ranges', expect.stringContaining('Expanded text: ')],
    ['35-ranges', 'compare-location.yaml', 'intersect-ranges', expect.stringContaining('Overlapping text: ')],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'set-language', "Set the English paragraph's proofing language to US English."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'set-east-asian-language', "Set the Japanese paragraph's East Asian language to Japanese."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'set-other-language', "Set the English paragraph's non-East-Asian language to US English."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'reset-language-detection', "Reset the English paragraph's language-detected flag. Get language and proofing settings to inspect it."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'disable-proofing', "Disabled spelling and grammar checking for the English paragraph. Get language and proofing settings to verify it."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'reset-spelling', "Reset the English paragraph's spelling-checked flag. Get language and proofing settings to inspect it."],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'reset-grammar', "Reset the English paragraph's grammar-checked flag. Get language and proofing settings to inspect it."],
    ['35-ranges', 'insert-and-read-formatted-content.yaml', 'get-html', expect.stringContaining('Range HTML: ')],
    ['35-ranges', 'insert-and-read-formatted-content.yaml', 'get-ooxml', expect.stringContaining('Range OOXML: ')],
    ['28-formatting', 'range-borders-and-shading-desktop.yaml', 'get-borders', "First paragraph's border formatting:"],
    ['35-ranges', 'inspect-range-layout-desktop.yaml', 'get-sections', 'Sections found: 3'],
    ['35-ranges', 'inspect-range-layout-desktop.yaml', 'get-frames', 'Frames found: 1'],
    ['35-ranges', 'inspect-range-layout-desktop.yaml', 'get-hyperlinks', 'Hyperlinks found: 1'],
    ['15-images', 'insert-and-inspect-floating-pictures-desktop.yaml', 'get-shapes', 'Shapes anchored in the first paragraph: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-controls', 'Content controls found: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-fields', 'Fields found: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-pictures', 'Inline pictures found: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-lists', 'Lists found: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-lists', 'List ID: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-tables', 'Tables found: 1'],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-hyperlink-ranges', 'Hyperlinks found: 1'],
    ['35-ranges', 'manage-range-bookmarks.yaml', 'get-bookmarks', 'Bookmarks found: 1'],
    ['35-ranges', 'split-words-of-first-paragraph.yaml', 'get-next-sentence', expect.stringContaining('Next sentence: ')],
    ['50-document', 'manage-footnotes.yaml', 'get-endnotes', 'Endnotes found: 1'],
    ['50-document', 'manage-tracked-changes.yaml', 'get-range-revisions', 'Revisions in the first paragraph: 1'],
    ['50-document', 'manage-tracked-changes.yaml', 'get-range-tracked-changes', expect.stringMatching(/^Tracked changes in the first paragraph: \d+$/)],
    ['50-document', 'manage-tracked-changes.yaml', 'get-first-tracked-change-range', expect.stringContaining('Tracked change range text: ')],
    ['99-preview-apis', 'read-range-underline.yaml', 'get-underline', 'Underline type: Single'],
    ['99-preview-apis', 'read-range-underline.yaml', 'get-underline', 'Has a single underline: true'],
  ] as const)('Word: %s/%s %s logs a single descriptive message', async (group, file, buttonId, message) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', group, file),
      buttonId,
      assertions: () => {
        expect(consoleSpy).toHaveBeenCalledWith(message);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['25-paragraph', 'paragraph-properties.yaml', 'get-formatting', 'Paragraph:', { firstLineIndent: 0, leftIndent: 0, rightIndent: 0, spaceBefore: 0 }],
    ['35-ranges', 'basic-range-operations.yaml', 'get-range', "First paragraph's properties:", { text: expect.any(String), isEmpty: false, style: 'Normal' }],
    ['28-formatting', 'character-formatting-and-case-desktop.yaml', 'get-formatting', "First paragraph's formatting:", { bold: true, italic: true }],
    ['35-ranges', 'inspect-and-adjust-range-boundaries-desktop.yaml', 'get-position', "First paragraph's position and story:", { start: 0, end: 40, storyLength: 80 }],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'get-proofing', "English paragraph's proofing settings:", { languageId: 'EnglishUS', languageDetected: false }],
    ['28-formatting', 'manage-language-and-proofing-desktop.yaml', 'get-proofing', "Japanese paragraph's proofing settings:", { languageIdFarEast: 'Japanese', languageDetected: false }],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-parent-table', 'Parent table:', { rowCount: 2, values: expect.any(Array) }],
    ['35-ranges', 'inspect-range-structure.yaml', 'get-parent-cell', 'Parent cell:', { rowIndex: expect.any(Number), cellIndex: expect.any(Number), value: expect.any(String) }],
    ['50-document', 'manage-tracked-changes.yaml', 'get-next-tracked-change', 'Next tracked change:', { author: expect.any(String), date: expect.any(Date), text: expect.any(String), type: expect.any(String) }],
  ] as const)('Word: %s/%s %s labels structured property output', async (group, file, buttonId, label, properties) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', group, file),
      buttonId,
      assertions: () => {
        expect(consoleSpy).toHaveBeenCalledWith(label, expect.objectContaining(properties));
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  describe('Word: character layout (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '28-formatting', 'apply-character-layout-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      wordMock.mockRange.text = 'AB12';
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers focused actions and replaces sample content on repeated setup', async () => {
      expect([...buttonHandlers.keys()]).toEqual([
        'setup', 'set-width', 'combine-characters', 'fit-text', 'set-horizontal-in-vertical',
        'set-two-lines', 'get-layout',
      ]);
      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([['AB12', 'Replace'], ['AB12', 'Replace']]);
      expect(wordMock.mockBody.insertParagraph).not.toHaveBeenCalled();
      expect(wordMock.mockBody.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.font.reset).toHaveBeenCalledTimes(2);
      expect(wordMock.mockRange.font.reset.mock.invocationCallOrder[0])
        .toBeLessThan(wordMock.mockContext.sync.mock.invocationCallOrder[0]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      ['set-width', 'characterWidth', 'Half', 'Full',
        "Converted the first paragraph's Latin characters and digits to full width."],
      ['combine-characters', 'combineCharacters', false, true,
        'Enabled combined characters on the first paragraph. Get layout settings to inspect the flag.'],
      ['fit-text', 'fitTextWidth', 0, 100,
        "Fitted the first paragraph's text into 100 current measurement units."],
      ['set-horizontal-in-vertical', 'horizontalInVertical', 'None', 'FitInLine',
        'Enabled horizontal-in-vertical layout on the first paragraph. Get layout settings to verify it.'],
      ['set-two-lines', 'twoLinesInOne', 'None', 'Parentheses',
        'Applied two-line text with parentheses to the first paragraph.'],
    ] as const)('%s targets the correct paragraph and labels its result', async (buttonId, property, initialValue, value, message) => {
      Object.assign(wordMock.mockRange, { [property]: initialValue });

      await clickButton(buttonHandlers, buttonId);

      expect(wordMock.mockRange[property]).toBe(value);
      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockBody.paragraphs.getLast).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith(message);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback loads layout only on the sample paragraph', async () => {
      await clickButton(buttonHandlers, 'get-layout');

      expect(wordMock.mockRange.load).toHaveBeenCalledWith(
        'text,characterWidth,combineCharacters,disableCharacterSpaceGrid,emphasisMark,fitTextWidth,horizontalInVertical,twoLinesInOne'
      );
      expect(wordMock.mockBody.paragraphs.getLast).not.toHaveBeenCalled();
      expect(consoleSpy.mock.calls).toEqual([
        ["First paragraph's character layout:", {
          text: 'AB12', characterWidth: 'Half', combineCharacters: false,
          disableCharacterSpaceGrid: wordMock.mockRange.disableCharacterSpaceGrid,
          emphasisMark: wordMock.mockRange.emphasisMark,
          fitTextWidth: 100, horizontalInVertical: 'None', twoLinesInOne: 'None',
        }],
      ]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'set-width', 'combine-characters', 'fit-text',
      'set-horizontal-in-vertical', 'set-two-lines', 'get-layout'
    ])('%s surfaces synchronization errors without logging success', async (buttonId) => {
      const error = new Error('Character layout operation failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: Japanese kana conversion (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '28-formatting', 'convert-japanese-kana-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      wordMock.mockRange.text = '\u30ab\u30bf\u30ab\u30ca';
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers only kana actions and recreates katakana text during setup', async () => {
      expect([...buttonHandlers.keys()]).toEqual(['setup', 'set-kana', 'get-kana']);

      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['\u30ab\u30bf\u30ab\u30ca', 'Replace'], ['\u30ab\u30bf\u30ab\u30ca', 'Replace'],
      ]);
      expect(wordMock.mockBody.insertParagraph).not.toHaveBeenCalled();
      expect(wordMock.mockBody.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.font.reset).toHaveBeenCalledTimes(2);
      expect(wordMock.mockRange.font.reset.mock.invocationCallOrder[0])
        .toBeLessThan(wordMock.mockContext.sync.mock.invocationCallOrder[0]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('conversion assigns hiragana to the independent sample paragraph', async () => {
      await clickButton(buttonHandlers, 'set-kana');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.kana).toBe('Hiragana');
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith("Converted the Japanese paragraph's text to hiragana.");
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback loads text and kana and logs a labeled plain object', async () => {
      await clickButton(buttonHandlers, 'get-kana');

      expect(wordMock.mockRange.load).toHaveBeenCalledWith('text,kana');
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith("Japanese paragraph's kana settings:", {
        text: '\u30ab\u30bf\u30ab\u30ca', kana: 'Katakana',
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'set-kana', 'get-kana'])('%s surfaces errors without logging success', async (buttonId) => {
      const error = new Error('Kana operation failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: floating pictures (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '15-images', 'insert-and-inspect-floating-pictures-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers focused actions and explicitly removes anchored shapes during repeated setup', async () => {
      expect([...buttonHandlers.keys()]).toEqual(['setup', 'insert-picture', 'get-shapes']);
      const existingShape = wordMock.mockBody.shapes.items[0];

      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.shapes.load).toHaveBeenCalledWith('items');
      expect(existingShape.delete).toHaveBeenCalledTimes(2);
      expect(wordMock.mockContext.sync.mock.invocationCallOrder[0])
        .toBeLessThan(existingShape.delete.mock.invocationCallOrder[0]);
      expect(existingShape.delete.mock.invocationCallOrder[0])
        .toBeLessThan(wordMock.mockBody.insertText.mock.invocationCallOrder[0]);
      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['Project summary: floating pictures are anchored to this paragraph.', 'Replace'],
        ['Project summary: floating pictures are anchored to this paragraph.', 'Replace'],
      ]);
      expect(wordMock.mockRange.insertPictureFromBase64).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(4);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('setup also works when the body has no anchored shapes', async () => {
      wordMock.mockBody.shapes.items = [];

      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText).toHaveBeenCalledTimes(1);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('insertion uses the first paragraph, explicit size and position, and a named shape', async () => {
      await clickButton(buttonHandlers, 'insert-picture');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith();
      expect(wordMock.mockRange.insertPictureFromBase64).toHaveBeenCalledWith(
        expect.stringMatching(/^iVBORw0KGgo/),
        { left: 20, top: 20, width: 90, height: 39 }
      );
      expect(wordMock.mockRange.shapes.items[0].name).toBe('FloatingPictureSample');
      expect(wordMock.mockRange.shapes.load).not.toHaveBeenCalled();
      expect(wordMock.mockContext.document.getSelection).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith(
        'Inserted a floating picture anchored to the first paragraph. Get anchored shapes to inspect it.'
      );
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback loads the anchored shapes and logs labeled plain properties', async () => {
      await clickButton(buttonHandlers, 'get-shapes');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith();
      expect(wordMock.mockRange.shapes.load).toHaveBeenCalledWith('items/name,items/type,items/width,items/height');
      expect(wordMock.mockRange.insertPictureFromBase64).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy.mock.calls).toEqual([
        ['Shapes anchored in the first paragraph: 1'],
        ['Anchored shape:', { name: 'RangeSamplePicture', type: 'Picture', width: 90, height: 39 }],
      ]);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback reports an empty anchored-shape collection without creating a picture', async () => {
      wordMock.mockRange.shapes.items = [];

      await clickButton(buttonHandlers, 'get-shapes');

      expect(consoleSpy.mock.calls).toEqual([['Shapes anchored in the first paragraph: 0']]);
      expect(wordMock.mockRange.insertPictureFromBase64).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'insert-picture', 'get-shapes'])('%s surfaces errors without logging success', async (buttonId) => {
      const error = new Error('Floating-picture action failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });

    test('setup does not log success if the cleanup and text-replacement batch fails', async () => {
      const error = new Error('Floating-picture setup failed.');
      wordMock.mockContext.sync.mockResolvedValueOnce(undefined).mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, 'setup');

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: range borders and shading (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '28-formatting', 'range-borders-and-shading-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('repeated setup restores baseline border and shading formatting without accumulating text', async () => {
      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'set-borders');
      await clickButton(buttonHandlers, 'set-shading');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['Project summary: borders and shading emphasize this text.', 'Replace'],
        ['Project summary: borders and shading emphasize this text.', 'Replace'],
      ]);
      expect(wordMock.mockRange.borders.items[0]).toMatchObject({
        color: '#808080', lineStyle: 'Single', lineWidth: 'Pt075', isVisible: true,
      });
      expect(wordMock.mockRange.shading).toMatchObject({
        backgroundPatternColor: '#FFFFFF', texture: 'None',
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('border formatting loads the range borders before applying a visible double blue line', async () => {
      await clickButton(buttonHandlers, 'set-borders');

      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.borders.load).toHaveBeenCalledWith('items');
      expect(wordMock.mockRange.borders.items[0]).toMatchObject({
        color: '#4472C4', lineStyle: 'Double', lineWidth: 'Pt150', isVisible: true,
      });
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(wordMock.mockRange.borders.load.mock.invocationCallOrder[0])
        .toBeLessThan(wordMock.mockContext.sync.mock.invocationCallOrder[0]);
      expect(wordMock.mockRange.shading.load).not.toHaveBeenCalled();
      expect(consoleSpy.mock.calls).toEqual([["Applied double blue borders to the first paragraph's text."]]);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('border readback loads and labels plain property values without changing the borders', async () => {
      const border = wordMock.mockRange.borders.items[0];
      Object.assign(border, { color: '#808080', lineStyle: 'Single', lineWidth: 'Pt075', isVisible: true });

      await clickButton(buttonHandlers, 'get-borders');

      expect(wordMock.mockRange.borders.load).toHaveBeenCalledWith(
        'items/color,items/lineStyle,items/lineWidth,items/isVisible'
      );
      expect(consoleSpy.mock.calls).toEqual([
        ["First paragraph's border formatting:"],
        ['Border:', { color: '#808080', lineStyle: 'Single', lineWidth: 'Pt075', isVisible: true }],
      ]);
      expect(consoleSpy.mock.calls[1][1]).not.toBe(border);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('shading changes the background color without changing borders or loading readback properties', async () => {
      const borderBefore = { ...wordMock.mockRange.borders.items[0] };

      await clickButton(buttonHandlers, 'set-shading');

      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.shading.backgroundPatternColor).toBe('#DDEBF7');
      expect(wordMock.mockRange.shading.load).not.toHaveBeenCalled();
      expect(wordMock.mockRange.borders.items[0]).toEqual(borderBefore);
      expect(consoleSpy.mock.calls).toEqual([['Applied pale blue shading.']]);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('shading readback loads and labels the current color without changing it', async () => {
      wordMock.mockRange.shading.backgroundPatternColor = '#DDEBF7';

      await clickButton(buttonHandlers, 'get-shading');

      expect(wordMock.mockRange.shading.load).toHaveBeenCalledWith('backgroundPatternColor');
      expect(consoleSpy.mock.calls).toEqual([['Range shading color: #DDEBF7']]);
      expect(wordMock.mockRange.shading.backgroundPatternColor).toBe('#DDEBF7');
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'set-borders', 'get-borders', 'set-shading', 'get-shading'])(
      '%s reports synchronization errors without logging success',
      async (buttonId) => {
        const error = new Error('Range formatting action failed.');
        wordMock.mockContext.sync.mockRejectedValueOnce(error);

        await clickButton(buttonHandlers, buttonId);

        expect(consoleErrorSpy).toHaveBeenCalledWith(error);
        expect(consoleSpy).not.toHaveBeenCalled();
      }
    );
  });

  test('Word: range-layout actions exclude the extracted picture and formatting workflows', () => {
    const buttonHandlers = new Map<string, Function>();
    (global as any).Word = createWordMock().mockObject;
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(
      path.join('samples', 'word', '35-ranges', 'inspect-range-layout-desktop.yaml')
    ));
    expect([...buttonHandlers.keys()]).toEqual([
      'setup', 'get-sections', 'get-frames', 'get-hyperlinks',
    ]);
  });

  describe('Word: character formatting and case (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '28-formatting', 'character-formatting-and-case-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers formatting actions and restores sample content, formatting, and display settings', async () => {
      expect([...buttonHandlers.keys()]).toEqual(['setup', 'get-formatting', 'set-case', 'show-marks']);

      for (let i = 0; i < 2; i++) {
        wordMock.mockRange.font.bold = false;
        wordMock.mockRange.showAll = true;
        await clickButton(buttonHandlers, 'setup');
        expect(wordMock.mockRange.showAll).toBe(false);
        expect(wordMock.mockRange.font).toEqual(expect.objectContaining({
          bold: true, italic: true, highlightColor: '#FFFF00',
        }));
      }

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['Project summary: the team is ready for review.', 'Replace'],
        ['Project summary: the team is ready for review.', 'Replace'],
      ]);
      expect(wordMock.mockBody.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.font.reset).toHaveBeenCalledTimes(2);
      expect(wordMock.mockRange.font.reset.mock.invocationCallOrder[0])
        .toBeLessThan(wordMock.mockContext.sync.mock.invocationCallOrder[0]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback loads and labels the text and all reported formatting properties', async () => {
      await clickButton(buttonHandlers, 'get-formatting');

      expect(wordMock.mockRange.load).toHaveBeenCalledWith(
        'text,bold,italic,boldBidirectional,italicBidirectional,case,highlightColorIndex,showAll'
      );
      expect(consoleSpy).toHaveBeenCalledWith("First paragraph's formatting:", {
        text: wordMock.mockRange.text,
        bold: true, italic: true, boldBidirectional: false, italicBidirectional: false,
        case: 'TitleSentence', highlightColorIndex: 'Yellow', showAll: false,
      });
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('uppercase conversion targets the sample paragraph', async () => {
      await clickButton(buttonHandlers, 'set-case');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.case).toBe('Upper');
      expect(consoleSpy).toHaveBeenCalledWith("Converted the first paragraph's text to uppercase.");
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('enables nonprinting characters on the first paragraph and reports the setting', async () => {
      await clickButton(buttonHandlers, 'show-marks');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalledTimes(1);
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith();
      expect(wordMock.mockRange.showAll).toBe(true);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith(
        'Enabled nonprinting characters for the first paragraph. Get character formatting to inspect the setting.'
      );

      await clickButton(buttonHandlers, 'get-formatting');

      expect(consoleSpy).toHaveBeenCalledWith("First paragraph's formatting:", expect.objectContaining({ showAll: true }));
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'get-formatting', 'set-case', 'show-marks'])('%s surfaces errors without success output', async (buttonId) => {
      const error = new Error('Character formatting failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: range boundaries (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '35-ranges', 'inspect-and-adjust-range-boundaries-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('registers only boundary actions and replaces sample text during setup', async () => {
      expect([...buttonHandlers.keys()]).toEqual(['setup', 'get-position', 'move-start', 'move-end']);
      await clickButton(buttonHandlers, 'setup');
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['Project summary: the team is ready for review.', 'Replace'],
        ['Project summary: the team is ready for review.', 'Replace'],
      ]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('position readback loads all reported properties', async () => {
      await clickButton(buttonHandlers, 'get-position');

      expect(wordMock.mockRange.load).toHaveBeenCalledWith(
        'id,start,end,storyLength,storyType,isEndOfRowMark,isTextVisibleOnScreen'
      );
      expect(consoleSpy).toHaveBeenCalledWith("First paragraph's position and story:", {
        id: 'range-1', start: 0, end: 40, storyLength: 80, storyType: 'MainText',
        isEndOfRowMark: false, isTextVisibleOnScreen: true,
      });
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['move-start', 'move-end'])('%s loads boundaries before modifying and selecting the range', async (buttonId) => {
      wordMock.mockRange.start = 10;
      wordMock.mockRange.end = 20;
      wordMock.mockContext.sync.mockImplementationOnce(async () => {
        expect(wordMock.mockRange.start).toBe(10);
        expect(wordMock.mockRange.end).toBe(20);
        expect(wordMock.mockRange.select).not.toHaveBeenCalled();
      });

      await clickButton(buttonHandlers, buttonId);

      expect(wordMock.mockRange.load).toHaveBeenCalledWith('start,end');
      expect(wordMock.mockRange.start).toBe(buttonId === 'move-start' ? 11 : 10);
      expect(wordMock.mockRange.end).toBe(buttonId === 'move-end' ? 19 : 20);
      expect(wordMock.mockRange.select).toHaveBeenCalledTimes(1);
      expect(wordMock.mockRange.insertText).not.toHaveBeenCalled();
      expect(wordMock.mockRange.delete).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['move-start', 'move-end'])('%s warns instead of selecting an empty range', async (buttonId) => {
      wordMock.mockRange.start = 10;
      wordMock.mockRange.end = 10;
      const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});

      await clickButton(buttonHandlers, buttonId);

      expect(warningSpy).toHaveBeenCalledWith('The paragraph is empty. Run Set up again.');
      expect(wordMock.mockRange.start).toBe(10);
      expect(wordMock.mockRange.end).toBe(10);
      expect(wordMock.mockRange.select).not.toHaveBeenCalled();
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each(['setup', 'get-position', 'move-start', 'move-end'])('%s surfaces errors without success output', async (buttonId) => {
      const error = new Error('Range-boundary operation failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  describe('Word: language and proofing (desktop)', () => {
    const snippetPath = path.join('samples', 'word', '28-formatting', 'manage-language-and-proofing-desktop.yaml');
    let wordMock: ReturnType<typeof createWordMock>;
    let japaneseRange: ReturnType<typeof createWordMock>['mockRange'];
    let buttonHandlers: Map<string, Function>;

    beforeEach(() => {
      wordMock = createWordMock();
      japaneseRange = { ...wordMock.mockRange, text: 'Japanese sample text', load: jest.fn() };
      wordMock.mockBody.paragraphs.getLast.mockReturnValue({
        ...wordMock.mockParagraph,
        getRange: jest.fn(() => japaneseRange),
      });
      (global as any).Word = wordMock.mockObject;
      buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(snippetPath));
    });

    test('setup replaces sample text and re-enables proofing on repeated runs', async () => {
      wordMock.mockRange.hasNoProofing = true;

      await clickButton(buttonHandlers, 'setup');
      wordMock.mockRange.hasNoProofing = true;
      await clickButton(buttonHandlers, 'setup');

      expect(wordMock.mockBody.insertText.mock.calls).toEqual([
        ['The project summarry is ready for reveiw. The team will discuss the launch schedule tomorrow.', 'Replace'],
        ['The project summarry is ready for reveiw. The team will discuss the launch schedule tomorrow.', 'Replace'],
      ]);
      expect(wordMock.mockBody.insertParagraph).toHaveBeenCalledTimes(2);
      expect(wordMock.mockBody.insertParagraph).toHaveBeenCalledWith(
        '\u3053\u306e\u30d7\u30ed\u30b8\u30a7\u30af\u30c8\u306f\u6765\u9031\u958b\u59cb\u4e88\u5b9a\u3067\u3059\u3002',
        'End'
      );
      expect(wordMock.mockBody.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.hasNoProofing).toBe(false);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(2);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([
      ['set-language', 'languageId', 'Unassigned', 'EnglishUS'],
      ['set-east-asian-language', 'languageIdFarEast', 'Unassigned', 'Japanese'],
      ['set-other-language', 'languageIdOther', 'Unassigned', 'EnglishUS'],
      ['reset-language-detection', 'languageDetected', true, false],
      ['disable-proofing', 'hasNoProofing', false, true],
      ['reset-spelling', 'spellingChecked', true, false],
      ['reset-grammar', 'grammarChecked', true, false],
    ] as const)('%s changes the intended paragraph property', async (buttonId, property, initialValue, value) => {
      Object.assign(wordMock.mockRange, { [property]: initialValue });
      Object.assign(japaneseRange, { [property]: initialValue });

      await clickButton(buttonHandlers, buttonId);

      const targetRange = buttonId === 'set-east-asian-language' ? japaneseRange : wordMock.mockRange;
      const otherRange = buttonId === 'set-east-asian-language' ? wordMock.mockRange : japaneseRange;
      expect(targetRange[property]).toBe(value);
      expect(otherRange[property]).toBe(initialValue);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('readback labels the two paragraphs and loads every reported property', async () => {
      await clickButton(buttonHandlers, 'get-proofing');

      for (const range of [wordMock.mockRange, japaneseRange]) {
        expect(range.load).toHaveBeenCalledWith(
          'text,languageId,languageIdFarEast,languageIdOther,languageDetected,hasNoProofing,spellingChecked,grammarChecked'
        );
      }
      expect(consoleSpy.mock.calls).toEqual([
        ["English paragraph's proofing settings:", {
          text: wordMock.mockRange.text,
          languageId: 'EnglishUS', languageIdFarEast: 'Japanese', languageIdOther: 'EnglishUS',
          languageDetected: false, hasNoProofing: false, spellingChecked: false, grammarChecked: false,
        }],
        ["Japanese paragraph's proofing settings:", {
          text: 'Japanese sample text',
          languageId: 'EnglishUS', languageIdFarEast: 'Japanese', languageIdOther: 'EnglishUS',
          languageDetected: false, hasNoProofing: false, spellingChecked: false, grammarChecked: false,
        }],
      ]);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test.each([true, false])('language detection reads its Boolean result after synchronization (%s)', async (value) => {
      let synchronized = false;
      wordMock.mockRange.detectLanguage.mockReturnValueOnce({
        get value() {
          expect(synchronized).toBe(true);
          return value;
        },
      });
      wordMock.mockContext.sync.mockImplementationOnce(async () => {
        synchronized = true;
      });

      await clickButton(buttonHandlers, 'detect-language');

      expect(wordMock.mockBody.paragraphs.getFirst).toHaveBeenCalled();
      expect(wordMock.mockParagraph.getRange).toHaveBeenCalledWith('Content');
      expect(wordMock.mockRange.detectLanguage).toHaveBeenCalledTimes(1);
      expect(wordMock.mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleSpy).toHaveBeenCalledWith(`Language detection result: ${value}`);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    });

    test('registers focused language and proofing actions', () => {
      expect([...buttonHandlers.keys()]).toEqual([
        'setup', 'set-language', 'set-east-asian-language', 'set-other-language',
        'reset-language-detection', 'detect-language', 'disable-proofing', 'reset-spelling', 'reset-grammar', 'get-proofing',
      ]);
      expect(wordMock.mockRange.detectLanguage).not.toHaveBeenCalled();
    });

    test.each(['disable-proofing', 'detect-language'])('%s surfaces synchronization errors without logging success', async (buttonId) => {
      const error = new Error('Proofing operation failed.');
      wordMock.mockContext.sync.mockRejectedValueOnce(error);

      await clickButton(buttonHandlers, buttonId);

      expect(consoleErrorSpy).toHaveBeenCalledWith(error);
      expect(consoleSpy).not.toHaveBeenCalled();
    });
  });

  test.each([false, true])('Word: range table inspection loads values before reporting tables (empty: %s)', async (empty) => {
    const { mockObject, mockRange, mockContext, mockBody } = createWordMock();
    const buttonHandlers = new Map<string, Function>();
    (global as any).Word = mockObject;
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '35-ranges', 'inspect-range-structure.yaml')));
    const tables = mockRange.tables;
    if (empty) {
      tables.items.length = 0;
    }

    await clickButton(buttonHandlers, 'get-tables');

    expect(mockBody.getRange).toHaveBeenCalled();
    expect(tables.load).toHaveBeenCalledWith('items/rowCount,items/values');
    expect(tables.load.mock.invocationCallOrder[0]).toBeLessThan(mockContext.sync.mock.invocationCallOrder[0]);
    expect(mockContext.sync.mock.invocationCallOrder[0]).toBeLessThan(consoleSpy.mock.invocationCallOrder[0]);
    expect(consoleSpy).toHaveBeenCalledWith(`Tables found: ${empty ? 0 : 1}`);
    if (!empty) {
      expect(consoleSpy).toHaveBeenCalledWith({ rowCount: 2, values: [['Task', 'Status'], ['Review', 'Ready']] });
    }
    expect(consoleSpy).toHaveBeenCalledTimes(empty ? 1 : 2);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    'get-bookmarks', 'set-bookmark-start', 'set-bookmark-end',
    'copy-bookmark', 'select-bookmark', 'check-bookmark', 'delete-bookmark',
  ])('Word: bookmark %s uses the typed bookmark operation', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-bookmarks.yaml'),
      buttonId,
      mockOptions: {
        bookmarkNames: buttonId === 'delete-bookmark'
          ? ['RangeSampleSummary', 'RangeSampleCopy'] : ['RangeSampleSummary'],
      },
      assertions: ({ mockContext, mockRange }) => {
        const bookmarks = mockRange.bookmarks;
        const summaryBookmark = bookmarks.items[0];
        expect(mockContext.sync).toHaveBeenCalled();
        switch (buttonId) {
          case 'get-bookmarks':
            expect(bookmarks.load).toHaveBeenCalledWith(
              'items/name,items/start,items/end,items/isEmpty,items/isColumn,items/storyType,items/range/text'
            );
            expect(consoleSpy).toHaveBeenCalledWith('Bookmark details:', {
              name: 'RangeSampleSummary', start: 0, end: 40,
              isEmpty: false, isColumn: false, storyType: 'MainText', text: mockRange.text,
            });
            break;
          case 'set-bookmark-start':
            expect(mockRange.load).toHaveBeenCalledWith('start');
            expect(bookmarks.load).toHaveBeenCalledWith('items/name,items/end');
            expect(summaryBookmark.start).toBe(8);
            expect(summaryBookmark.end).toBe(40);
            break;
          case 'set-bookmark-end':
            expect(mockRange.load).toHaveBeenCalledWith('end');
            expect(bookmarks.load).toHaveBeenCalledWith('items/name,items/start');
            expect(summaryBookmark.end).toBe(39);
            expect(summaryBookmark.start).toBe(0);
            break;
          case 'copy-bookmark':
            expect(summaryBookmark.copyTo).toHaveBeenCalledWith('RangeSampleCopy');
            break;
          case 'select-bookmark':
            expect(summaryBookmark.select).toHaveBeenCalled();
            break;
          case 'check-bookmark':
            expect(bookmarks.exists).toHaveBeenCalledWith('RangeSampleCopy');
            expect(consoleSpy).toHaveBeenCalledWith('RangeSampleCopy exists: false');
            break;
          case 'delete-bookmark':
            expect(bookmarks.items[1].delete).toHaveBeenCalled();
            expect(summaryBookmark.delete).not.toHaveBeenCalled();
            expect(mockRange.delete).not.toHaveBeenCalled();
            break;
        }
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['clear-paragraph', 'clear', 'delete'],
    ['delete-paragraph', 'delete', 'clear'],
  ])('Word: %s invokes the paragraph operation, not a range operation', async (buttonId, method, otherMethod) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '25-paragraph', 'basic-paragraph-operations.yaml'),
      buttonId,
      assertions: ({ mockParagraph, mockRange }) => {
        expect(mockParagraph[method]).toHaveBeenCalledTimes(1);
        expect(mockParagraph[otherMethod]).not.toHaveBeenCalled();
        expect(mockRange[method]).not.toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'set-bookmark-start', 'set-bookmark-end', 'copy-bookmark', 'select-bookmark', 'delete-bookmark',
  ])('Word: bookmark %s reports a missing bookmark', async (buttonId) => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-bookmarks.yaml'),
      buttonId,
      mockOptions: { bookmarkNames: [] },
      assertions: () => {
        expect(warnSpy).toHaveBeenCalledWith(
          buttonId === 'delete-bookmark'
            ? 'RangeSampleCopy was not found. Choose Copy bookmark first.'
            : 'RangeSampleSummary was not found. Choose Insert bookmark first.'
        );
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['indent-first-line', 'firstLineIndent', 36],
    ['indent-right', 'rightIndent', 72],
    ['space-before', 'spaceBefore', 24],
  ])('Word: %s assigns the requested paragraph property', async (buttonId, property, value) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '25-paragraph', 'paragraph-properties.yaml'),
      buttonId: String(buttonId),
      assertions: ({ mockParagraph }) => {
        expect(mockParagraph[property]).toBe(value);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['insert-html', 'insertHtml', expect.stringContaining('<b>Project update:</b>')],
    ['insert-ooxml', 'insertOoxml', expect.stringContaining('<pkg:package')],
  ])('Word: %s replaces content through the Paragraph API', async (buttonId, method, markup) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '25-paragraph', 'insert-and-read-paragraph-markup.yaml'),
      buttonId,
      assertions: ({ mockParagraph, mockRange }) => {
        expect(mockParagraph[method]).toHaveBeenCalledWith(markup, 'Replace');
        expect(mockRange[method]).not.toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: bookmark copy reports an existing copy without overwriting it', async () => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-bookmarks.yaml'),
      buttonId: 'copy-bookmark',
      mockOptions: { bookmarkNames: ['RangeSampleSummary', 'RangeSampleCopy'] },
      assertions: ({ mockRange }) => {
        expect(mockRange.bookmarks.items[0].copyTo).not.toHaveBeenCalled();
        expect(warnSpy).toHaveBeenCalledWith(
          'RangeSampleCopy already exists. Delete the copied bookmark before copying again.'
        );
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['check-next', 'getNextOrNullObject', 'Next paragraph: Neighbor paragraph.'],
    ['check-previous', 'getPreviousOrNullObject', 'Previous paragraph: Neighbor paragraph.'],
  ])('Word: %s handles both null and non-null paragraphs', async (buttonId, method, message) => {
    const { mockObject, mockParagraph } = createWordMock();
    const neighbor = { isNullObject: false, text: 'Neighbor paragraph.', load: jest.fn() };
    const getNeighbor = jest.fn(() => neighbor);
    Object.assign(mockParagraph, { [method]: getNeighbor });
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '25-paragraph', 'basic-paragraph-operations.yaml')));
    await clickButton(buttonHandlers, buttonId);
    expect(consoleSpy).toHaveBeenCalledWith(message);

    neighbor.isNullObject = true;
    Object.defineProperty(neighbor, 'text', { get: () => { throw new Error('Null paragraph text is unavailable.'); } });
    await clickButton(buttonHandlers, buttonId);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
    expect(getNeighbor).toHaveBeenCalledTimes(2);
  });

  test('Word: paragraph sentences use the paragraph-specific argument order', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '25-paragraph', 'basic-paragraph-operations.yaml'),
      buttonId: 'get-sentences',
      assertions: ({ mockParagraph }) => {
        expect(mockParagraph.getTextRanges).toHaveBeenCalledWith(['.'], true);
        const sentences = mockParagraph.getTextRanges.mock.results[0].value;
        expect(sentences.load).toHaveBeenCalledWith('items/text');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: bookmark existence reports a present copy', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-bookmarks.yaml'),
      buttonId: 'check-bookmark',
      mockOptions: { bookmarkNames: ['RangeSampleSummary', 'RangeSampleCopy'] },
      assertions: () => {
        expect(consoleSpy).toHaveBeenCalledWith('RangeSampleCopy exists: true');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each(['set-bookmark-start', 'set-bookmark-end'])(
    'Word: bookmark %s rejects a boundary that would cross the other endpoint',
    async (buttonId) => {
      const { mockObject, mockRange, mockContext } = createWordMock();
      const summaryBookmark = mockRange.bookmarks.items[0];
      if (buttonId === 'set-bookmark-start') {
        summaryBookmark.end = 8;
      } else {
        summaryBookmark.start = 39;
      }
      (global as any).Word = mockObject;
      const buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(
        path.join('samples', 'word', '35-ranges', 'manage-range-bookmarks.yaml')
      ));
      const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      await clickButton(buttonHandlers, buttonId);
      expect(warnSpy).toHaveBeenCalledWith(
        'The bookmark is too short. Run Set up and Insert bookmark again.'
      );
      expect(summaryBookmark.start).toBe(buttonId === 'set-bookmark-start' ? 0 : 39);
      expect(summaryBookmark.end).toBe(buttonId === 'set-bookmark-start' ? 8 : 40);
      expect(mockContext.sync).toHaveBeenCalledTimes(1);
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test('Word: Range.split uses the Range argument order', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'split-words-of-first-paragraph.yaml'),
      buttonId: 'highlight',
      assertions: ({ mockRange }) => {
        expect(mockRange.split).toHaveBeenCalledWith([' '], false, true, true);
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: editing permissions grants access to Everyone on the first paragraph', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-editing-permissions-desktop.yaml'),
      buttonId: 'add-editor',
      assertions: ({ mockContext, mockBody, mockParagraph, mockRange }) => {
        expect(mockBody.paragraphs.getFirst).toHaveBeenCalled();
        expect(mockParagraph.getRange).toHaveBeenCalledWith('Content');
        expect(mockRange.editors.addByType).toHaveBeenCalledWith('Everyone');
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: editing permissions reads entries by index and logs loaded properties', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '35-ranges', 'manage-range-editing-permissions-desktop.yaml'),
      buttonId: 'get-editors',
      assertions: ({ mockRange }) => {
        expect(mockRange.editors.getCount).toHaveBeenCalledTimes(1);
        expect(mockRange.editors.getItemAt).toHaveBeenCalledTimes(1);
        expect(mockRange.editors.getItemAt).toHaveBeenCalledWith(0);
        const editor = mockRange.editors.getItemAt.mock.results[0].value;
        expect(editor.load).toHaveBeenCalledWith('name,id');
        expect(consoleSpy).toHaveBeenCalledWith('Editing-permission entries: 1');
        expect(consoleSpy).toHaveBeenCalledWith({ name: 'Everyone', id: 'Everyone' });
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['expand-ranges-safely', 'expandToOrNullObject', 'cannot be combined'],
    ['intersect-ranges-safely', 'intersectWithOrNullObject', 'does not overlap'],
  ] as const)('Word: %s reports a null range', async (buttonId, method, warning) => {
    const { mockObject, mockRange } = createWordMock();
    const nullRange = { ...mockRange, isNullObject: true, load: jest.fn() };
    // Null ranges have no readable text; returning undefined here would conceal an invalid read.
    Object.defineProperty(nullRange, 'text', { get: () => { throw new Error('Null range text is unavailable.'); } });
    mockRange[method].mockReturnValue(nullRange);
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '35-ranges', 'compare-location.yaml')));
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    await clickButton(buttonHandlers, buttonId);
    expect(warnSpy).toHaveBeenCalledWith(expect.stringContaining(warning));
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    'setup',
    'get-all-tracked-changes',
    'get-first-tracked-change-or-null',
    'get-first-tracked-change-range',
    'get-next-tracked-change',
    'accept-first-tracked-change',
    'reject-first-tracked-change',
    'accept-all-tracked-changes',
    'reject-all-tracked-changes',
  ])('Word: manage tracked changes %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'manage-tracked-changes.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([0, 1, 2])('Word: safe tracked-change traversal handles %s changes', async (count) => {
    const { mockObject, mockBody, mockContext } = createWordMock();
    const trackedChanges = mockBody.getTrackedChanges();
    const firstChange = trackedChanges.items[0];
    const secondChange = { ...firstChange, text: 'Second change', load: jest.fn(), getNextOrNullObject: jest.fn() };
    const nullChange = { ...firstChange, isNullObject: true, load: jest.fn() };
    for (const property of ['author', 'date', 'text', 'type']) {
      Object.defineProperty(nullChange, property, {
        get: () => { throw new Error('Null tracked-change properties are unavailable.'); },
      });
    }
    trackedChanges.getFirstOrNullObject.mockReturnValue(count === 0 ? nullChange : firstChange);
    firstChange.getNextOrNullObject.mockReturnValue(count === 2 ? secondChange : nullChange);
    secondChange.getNextOrNullObject.mockReturnValue(nullChange);
    const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '50-document', 'manage-tracked-changes.yaml')));

    await clickButton(buttonHandlers, 'walk-tracked-changes');

    expect(trackedChanges.getFirstOrNullObject).toHaveBeenCalledTimes(1);
    expect(nullChange.load).not.toHaveBeenCalled();
    expect(firstChange.getNextOrNullObject).toHaveBeenCalledTimes(count > 0 ? 1 : 0);
    expect(secondChange.getNextOrNullObject).toHaveBeenCalledTimes(count === 2 ? 1 : 0);
    if (count === 0) {
      expect(warningSpy).toHaveBeenCalledWith('No tracked changes were found. Run Set up to create tracked changes.');
      expect(firstChange.load).not.toHaveBeenCalled();
      expect(consoleSpy).not.toHaveBeenCalled();
    } else {
      expect(firstChange.load).toHaveBeenCalledWith(['author', 'date', 'text', 'type']);
      expect(consoleSpy).toHaveBeenCalledWith('Tracked change 1:', {
        author: firstChange.author, date: firstChange.date, text: firstChange.text, type: firstChange.type,
      });
      if (count === 2) {
        expect(secondChange.load).toHaveBeenCalledWith(['author', 'date', 'text', 'type']);
        expect(consoleSpy).toHaveBeenCalledWith('Tracked change 2:', {
          author: secondChange.author, date: secondChange.date, text: secondChange.text, type: secondChange.type,
        });
      }
      expect(consoleSpy).toHaveBeenCalledWith(`Reached the end of ${count} tracked changes.`);
      expect(warningSpy).not.toHaveBeenCalled();
    }
    expect(mockContext.sync).toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([true, false])('Word: tracked-change summary counts types (has changes: %s)', async (hasChanges) => {
    const { mockObject, mockBody } = createWordMock();
    const trackedChanges = mockBody.getTrackedChanges();
    const firstChange = trackedChanges.items[0];
    trackedChanges.items = hasChanges
      ? ['Added', 'Deleted', 'Added', 'Formatted', 'None'].map(type => ({ ...firstChange, type }))
      : [];
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '50-document', 'manage-tracked-changes.yaml')));

    await clickButton(buttonHandlers, 'get-tracked-change-summary');

    expect(trackedChanges.load).toHaveBeenCalledWith('items/type');
    expect(consoleSpy).toHaveBeenCalledWith(`Total tracked changes: ${hasChanges ? 5 : 0}`);
    expect(consoleSpy).toHaveBeenCalledWith(`Added changes: ${hasChanges ? 2 : 0}`);
    for (const type of ['Deleted', 'Formatted', 'None']) {
      expect(consoleSpy).toHaveBeenCalledWith(`${type} changes: ${hasChanges ? 1 : 0}`);
    }
    expect(firstChange.accept).not.toHaveBeenCalled();
    expect(firstChange.reject).not.toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Word: revision metadata includes formatting and collection position', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'manage-tracked-changes.yaml'),
      buttonId: 'get-range-revisions',
      assertions: ({ mockRange }) => {
        expect(mockRange.revisions.load).toHaveBeenCalledWith(
          'items/author,items/date,items/type,items/index,items/formatDescription'
        );
        expect(consoleSpy).toHaveBeenCalledWith('Revision properties for item 1:', {
          author: 'Mock Author',
          date: new Date('2024-01-01'),
          type: 'Insert',
          index: 1,
          formatDescription: '',
        });
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    ['get-first-revision-range', true],
    ['get-first-revision-range', false],
    ['accept-first-revision', true],
    ['accept-first-revision', false],
    ['reject-first-revision', true],
    ['reject-first-revision', false],
  ] as const)('Word: %s handles revision availability (%s)', async (buttonId, hasRevision) => {
    const { mockObject, mockContext, mockRange } = createWordMock();
    const revision = mockRange.revisions.items[0];
    if (!hasRevision) {
      mockRange.revisions.items.length = 0;
    }
    const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '50-document', 'manage-tracked-changes.yaml')));

    await clickButton(buttonHandlers, buttonId);

    expect(mockRange.revisions.load).toHaveBeenCalledWith('items');
    if (!hasRevision) {
      expect(warningSpy).toHaveBeenCalledWith('No revisions were found. Run Set up to create tracked changes.');
      expect(mockRange.select).not.toHaveBeenCalled();
      expect(revision.accept).not.toHaveBeenCalled();
      expect(revision.reject).not.toHaveBeenCalled();
    } else if (buttonId === 'get-first-revision-range') {
      expect(mockRange.load).toHaveBeenCalledWith('text');
      expect(mockRange.select).toHaveBeenCalled();
      expect(consoleSpy).toHaveBeenCalledWith(`First revision range text: ${mockRange.text}`);
    } else if (buttonId === 'accept-first-revision') {
      expect(revision.accept).toHaveBeenCalledTimes(1);
      expect(revision.reject).not.toHaveBeenCalled();
    } else {
      expect(revision.reject).toHaveBeenCalledTimes(1);
      expect(revision.accept).not.toHaveBeenCalled();
    }
    expect(mockContext.sync).toHaveBeenCalled();
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test('Word: tracked move setup creates two paragraphs and enables move tracking', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'track-moved-text.yaml'),
      buttonId: 'setup',
      assertions: ({ mockContext, mockBody, mockRange }) => {
        expect(mockBody.clear).toHaveBeenCalled();
        expect(mockBody.insertParagraph).toHaveBeenNthCalledWith(
          1, 'This paragraph stays in place.', 'Start'
        );
        expect(mockBody.insertParagraph).toHaveBeenNthCalledWith(
          2, 'Move this entire paragraph above the first paragraph.', 'End'
        );
        expect(mockContext.document.trackMoves).toBe(true);
        expect(mockContext.document.changeTrackingMode).toBe('TrackAll');
        expect(mockRange.select).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each(['MovedFrom', 'MovedTo', 'Insert', 'Empty'])(
    'Word: moved revision range handles %s revisions',
    async (revisionType) => {
      const { mockObject, mockContext, mockRange } = createWordMock();
      const revisions = mockContext.document.revisions;
      const revision = revisions.items[0];
      mockRange.revisions.items.length = 0;
      revision.type = revisionType;
      if (revisionType === 'Empty') {
        revisions.items.length = 0;
      }
      const movedRange = { ...mockRange, text: 'Moved sample text', load: jest.fn(), select: jest.fn() };
      const movedRangeGetter = jest.spyOn(revision, 'movedRange', 'get').mockReturnValue(movedRange);
      const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      (global as any).Word = mockObject;
      const buttonHandlers = new Map<string, Function>();
      (global as any).document = createMockDocument(buttonHandlers);
      executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '50-document', 'track-moved-text.yaml')));

      await clickButton(buttonHandlers, 'get-moved-revision-range');

      expect(revisions.load).toHaveBeenCalledWith('items/type');
      expect(mockRange.revisions.load).not.toHaveBeenCalled();
      if (revisionType === 'MovedFrom' || revisionType === 'MovedTo') {
        expect(movedRangeGetter).toHaveBeenCalled();
        expect(movedRange.load).toHaveBeenCalledWith('text');
        expect(movedRange.select).toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith('Moved revision range text: Moved sample text');
        expect(warningSpy).not.toHaveBeenCalled();
      } else {
        expect(movedRangeGetter).not.toHaveBeenCalled();
        expect(movedRange.select).not.toHaveBeenCalled();
        expect(consoleSpy).toHaveBeenCalledWith(
          'Revision types found:', revisionType === 'Empty' ? [] : ['Insert']
        );
        expect(warningSpy).toHaveBeenCalledWith(
          'No tracked move was found. Move an entire paragraph as described in the task pane; moving a phrase may produce insertion and deletion revisions instead.'
        );
      }
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test.each([
    'setup',
    'get-first-section',
    'get-section-body',
    'get-sections',
    'get-next-section',
    'get-next-section-or-null',
    'add-next-section',
    'add-even-section',
    'add-odd-section',
    'add-continuous-section',
  ])('Word: manage sections %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'insert-section-breaks.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'setup',
    'apply-layout',
    'apply-page-borders',
    'protect-section',
    'get-page-setup',
    'get-section-protection',
  ])('Word: manage section layout %s action executes without runtime errors', async (buttonId) => {
    (global as any).Office = {
      context: {
        requirements: {
          isSetSupported: jest.fn(() => true),
        },
      },
    };

    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '50-document', 'manage-section-starts.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    'setup',
    'get-row-properties',
    'update-row-data',
    'update-row-formatting',
    'insert-row',
    'delete-row',
    'get-column-properties',
    'update-column-formatting',
    'get-cell-properties',
    'update-cell-data',
    'update-cell-formatting',
  ])('Word: manage table rows, columns, and cells %s action executes without runtime errors', async (buttonId) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '40-tables', 'manage-table-rows-columns-cells.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('Word: table structure setup replaces the document with a sample table', async () => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '40-tables', 'manage-table-structure.yaml'),
      buttonId: 'setup',
      assertions: ({ mockContext, mockBody }) => {
        expect(mockBody.clear).toHaveBeenCalled();
        expect(mockBody.insertTable).toHaveBeenCalledWith(4, 3, 'Start', [
          ['Region', 'Sales', 'Status'],
          ['North', '$125,000', 'On track'],
          ['South', '$98,000', 'Needs review'],
          ['West', '$143,000', 'On track'],
        ]);
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { buttonId: 'add-columns', method: 'addColumns', args: ['End', 1] },
    { buttonId: 'add-rows', method: 'addRows', args: ['End', 1] },
    { buttonId: 'delete-columns', method: 'deleteColumns', args: [2, 1] },
    { buttonId: 'delete-rows', method: 'deleteRows', args: [1, 1] },
    { buttonId: 'insert-paragraph', method: 'insertParagraph', args: ['Quarterly sales', 'Before'] },
    {
      buttonId: 'insert-table',
      method: 'insertTable',
      args: [2, 2, 'After', [['Item', 'Note'], ['Sales', 'Review quarterly totals.']]],
    },
  ])('Word: table structure $buttonId uses the Table method', async ({ buttonId, method, args }) => {
    await runWordSnippetTest({
      snippetPath: path.join('samples', 'word', '40-tables', 'manage-table-structure.yaml'),
      buttonId,
      assertions: ({ mockContext }) => {
        const table = mockContext.document.body.tables.getFirst();
        expect(table[method]).toHaveBeenCalledWith(...args);
        expect(mockContext.sync).toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    {
      buttonId: 'delete-columns',
      warning: 'Keep at least one column. Add a column or choose Set up to reset the sample.',
    },
    {
      buttonId: 'delete-rows',
      warning: 'Keep the header row. Add a row or choose Set up to reset the sample.',
    },
  ])('Word: table structure $buttonId preserves the final row or column', async ({ buttonId, warning }) => {
    const { mockObject, mockTable } = createWordMock();
    Object.assign(mockTable, { rowCount: 1 });
    mockTable.rows.getFirst().cellCount = 1;
    (global as any).Word = mockObject;
    const buttonHandlers = new Map<string, Function>();
    (global as any).document = createMockDocument(buttonHandlers);
    const warningSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    executeSnippetCode(loadSnippetByPath(path.join('samples', 'word', '40-tables', 'manage-table-structure.yaml')));

    await clickButton(buttonHandlers, buttonId);

    expect(mockTable.deleteColumns).not.toHaveBeenCalled();
    expect(mockTable.deleteRows).not.toHaveBeenCalled();
    expect(warningSpy).toHaveBeenCalledWith(warning);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    {
      snippetPath: path.join('samples', 'word', '42-reference-tables', 'table-of-authorities.yaml'),
      buttonIds: ['setup', 'mark-citations', 'create-table-of-authorities', 'get-properties', 'set-properties', 'delete-table'],
    },
    {
      snippetPath: path.join('samples', 'word', '42-reference-tables', 'table-of-contents.yaml'),
      buttonIds: ['setup', 'create-table-of-contents', 'get-properties', 'set-properties', 'update-page-numbers', 'delete-table'],
    },
    {
      snippetPath: path.join('samples', 'word', '42-reference-tables', 'table-of-figures.yaml'),
      buttonIds: ['setup', 'mark-entries', 'create-table-of-figures', 'get-properties', 'set-properties', 'update-page-numbers', 'delete-table'],
      mockOptions: { paragraphText: 'Figure 1: Quarterly revenue' },
    },
  ])('Word: $snippetPath actions execute without runtime errors', async ({ snippetPath, buttonIds, mockOptions }) => {
    for (const buttonId of buttonIds) {
      await runWordSnippetTest({ snippetPath, buttonId, mockOptions });
    }
  });

  test.each([
    'setup',
    'set-alignment',
    'set-indents',
    'set-spacing',
    'set-pagination',
    'get-paragraph-format',
  ])(
    'Word: paragraph format %s action executes without runtime errors',
    async (buttonId) => {
      await runWordSnippetTest({
        snippetPath: path.join('samples', 'word', '28-formatting', 'paragraph-format.yaml'),
        buttonId,
        assertions: ({ mockContext, mockParagraphFormat, mockStyles }) => {
          expect(mockContext.sync).toHaveBeenCalled();
          expect(
            mockStyles.getByNameOrNullObject.mock.calls.length + mockStyles.getByName.mock.calls.length
          ).toBeGreaterThan(0);

          if (buttonId === 'set-alignment') {
            expect(mockParagraphFormat.alignment).toBe('Justified');
          }

          if (buttonId === 'set-indents') {
            expect(mockParagraphFormat.firstLineIndent).toBe(18);
            expect(mockParagraphFormat.leftIndent).toBe(24);
            expect(mockParagraphFormat.rightIndent).toBe(12);
          }

          if (buttonId === 'set-spacing') {
            expect(mockParagraphFormat.lineSpacing).toBe(18);
            expect(mockParagraphFormat.spaceAfter).toBe(12);
            expect(mockParagraphFormat.spaceBefore).toBe(6);
          }

          if (buttonId === 'set-pagination') {
            expect(mockParagraphFormat.keepTogether).toBe(true);
            expect(mockParagraphFormat.keepWithNext).toBe(true);
            expect(mockParagraphFormat.widowControl).toBe(true);
          }

          if (buttonId === 'get-paragraph-format') {
            expect(mockParagraphFormat.load).toHaveBeenCalled();
            expect(mockParagraphFormat.toJSON).toHaveBeenCalled();
          }

          expect(consoleErrorSpy).not.toHaveBeenCalled();
        },
      });
    }
  );

  test.each([
    'setup',
    'set-border-type',
    'set-border-width',
    'set-border-color',
    'get-border-properties',
    'set-background-color',
    'set-foreground-color',
    'set-texture',
    'get-shading',
  ])(
    'Word: manage styles %s action executes without runtime errors',
    async (buttonId) => {
      await runWordSnippetTest({
        snippetPath: path.join('samples', 'word', '28-formatting', 'manage-styles.yaml'),
        buttonId,
        assertions: ({ mockContext, mockShading, mockStyle, mockStyles }) => {
          expect(mockContext.sync).toHaveBeenCalled();
          expect(
            mockStyles.getByNameOrNullObject.mock.calls.length + mockStyles.getByName.mock.calls.length
          ).toBeGreaterThan(0);

          if (buttonId === 'set-border-type') {
            expect(mockStyle.borders.outsideBorderType).toBe('Dashed');
          }

          if (buttonId === 'set-border-width') {
            expect(mockStyle.borders.outsideBorderWidth).toBe('Pt225');
          }

          if (buttonId === 'set-border-color') {
            expect(mockStyle.borders.outsideBorderColor).toBe('#4472C4');
          }

          if (buttonId === 'get-border-properties') {
            expect(mockStyle.borders.load).toHaveBeenCalledWith(
              'outsideBorderColor, outsideBorderType, outsideBorderWidth'
            );
          }

          if (buttonId === 'set-background-color') {
            expect(mockShading.backgroundPatternColor).toBe('#D9EAF7');
          }

          if (buttonId === 'set-foreground-color') {
            expect(mockShading.foregroundPatternColor).toBe('#1F4E78');
          }

          if (buttonId === 'set-texture') {
            expect(mockShading.texture).toBe('DarkTrellis');
          }

          if (buttonId === 'get-shading') {
            expect(mockShading.load).toHaveBeenCalledWith(
              'backgroundPatternColor, foregroundPatternColor, texture'
            );
          }

          expect(consoleErrorSpy).not.toHaveBeenCalled();
        },
      });
    }
  );
});

describe('Runtime Execution Tests - Linked entity load service', () => {
  test('uses the linked entity load service registration signature', () => {
    const snippet = loadSnippetByPath(path.join('samples', 'excel', '20-data-types', 'data-types-linked-entity-load-service.yaml'));
    const source = ts.createSourceFile('snippet.ts', snippet.script.content, ts.ScriptTarget.Latest, true);
    const loadService = source.statements.find((statement): statement is ts.FunctionDeclaration =>
      ts.isFunctionDeclaration(statement) && statement.name?.text === 'contosoLoadService'
    );
    if (!loadService) {
      throw new Error('The linked entity custom function was not found.');
    }
    const tags = ts.getJSDocTags(loadService).map((tag) => tag.tagName.text.toLowerCase());
    expect(tags).toContain('linkedentityloadservice');
    expect(tags).not.toContain('linkedentitydataprovider');
    expect(loadService.parameters).toHaveLength(1);
    const requestParameter = loadService.parameters[0];
    expect(requestParameter.type?.kind).toBe(ts.SyntaxKind.UnknownKeyword);
    expect(ts.getJSDocType(requestParameter)?.kind).toBe(ts.SyntaxKind.UnknownKeyword);
    expect(requestParameter.questionToken).toBeUndefined();
    expect(requestParameter.dotDotDotToken).toBeUndefined();
    expect(requestParameter.initializer).toBeUndefined();
    const returnType = ts.getJSDocReturnType(loadService);
    expect(returnType?.kind).toBe(ts.SyntaxKind.AnyKeyword);
    // Script Lab compares explicit TypeScript and JSDoc return syntax kinds, not their assignability.
    expect(loadService.type?.kind ?? returnType?.kind).toBe(returnType?.kind);
  });

  function createLoadService() {
    const snippet = loadSnippetByPath(path.join('samples', 'excel', '20-data-types', 'data-types-linked-entity-load-service.yaml'));
    const code = ts.transpileModule(`${snippet.script.content}\ncontosoLoadService;`, {
      compilerOptions: { target: ts.ScriptTarget.ES2024, module: ts.ModuleKind.None },
    }).outputText;
    class CustomFunctionError extends Error {
      constructor(public code: string, message: string) {
        super(message);
      }
    }
    const errorSpy = jest.fn();
    const loadService = runInNewContext(code, {
      console: { log: jest.fn(), error: errorSpy },
      CustomFunctions: { Error: CustomFunctionError, ErrorCode: { notAvailable: '#N/A' } },
    }) as (request: unknown) => {
      entities: Array<{
        id: { entityId: string; domainId: string; serviceId: number; culture: string };
        properties: Record<string, unknown>;
      }>;
    };
    return { loadService, errorSpy };
  }

  test('returns a product card with deferred category and supplier links', () => {
    const { loadService, errorSpy } = createLoadService();
    const response = loadService(JSON.stringify({
      domainId: 'products', entities: [{ entityId: 'P1', culture: 'en-US' }],
    }));
    expect(response.entities).toHaveLength(1);
    expect(response.entities[0]).toMatchObject({
      type: 'LinkedEntity', text: 'Chai', basicType: 'Error', basicValue: '#VALUE!',
      id: { entityId: 'P1', domainId: 'products', serviceId: 268436224, culture: 'en-US' },
      properties: { 'Unit Price': { type: 'FormattedNumber', basicValue: 18 } },
      layouts: { card: { title: { property: 'Product Name' } } },
    });
    expect(response.entities[0].properties.Category).toEqual({
      type: 'LinkedEntity', text: 'Beverages', basicType: 'Error', basicValue: '#VALUE!',
      id: { entityId: 'C1', domainId: 'categories', serviceId: 268436224, culture: 'en-US' },
    });
    expect(response.entities[0].properties.Supplier).toEqual({
      type: 'LinkedEntity', text: 'Exotic Liquids', basicType: 'Error', basicValue: '#VALUE!',
      id: { entityId: 'S1', domainId: 'suppliers', serviceId: 268436224, culture: 'en-US' },
    });
    expect(errorSpy).not.toHaveBeenCalled();
  });

  test.each([
    { domainId: 'products', entityId: 'P1', property: 'Product Name', value: 'Chai' },
    { domainId: 'categories', entityId: 'C1', property: 'Category Name', value: 'Beverages' },
    { domainId: 'suppliers', entityId: 'S1', property: 'Contact Name', value: 'Ema Vargova' },
  ])('resolves $domainId in request order and preserves cultures', ({ domainId, entityId, property, value }) => {
    const { loadService } = createLoadService();
    const response = loadService(JSON.stringify({
      domainId, entities: [{ entityId, culture: 'fr-FR' }, { entityId, culture: 'en-US' }],
    }));
    expect(response.entities.map((entity) => entity.id)).toEqual([
      { entityId, domainId, serviceId: 268436224, culture: 'fr-FR' },
      { entityId, domainId, serviceId: 268436224, culture: 'en-US' },
    ]);
    response.entities.forEach((entity) => expect(entity.properties[property]).toEqual({ type: 'String', basicValue: value }));
  });

  test.each([
    undefined,
    null,
    42,
    { domainId: 'products', entities: [{ entityId: 'P1', culture: 'en-US' }] },
    'not JSON',
    'null',
    '{}',
    JSON.stringify({ domainId: 'products', entities: [null] }),
    JSON.stringify({ domainId: 'products', entities: [{ entityId: 'P1' }] }),
    JSON.stringify({ domainId: 'unknown', entities: [{ entityId: 'P1', culture: 'en-US' }] }),
    JSON.stringify({ domainId: 'products', entities: [{ entityId: 'missing', culture: 'en-US' }] }),
    JSON.stringify({ domainId: 'categories', entities: [{ entityId: 'missing', culture: 'en-US' }] }),
    JSON.stringify({ domainId: 'suppliers', entities: [{ entityId: 'missing', culture: 'en-US' }] }),
  ])('reports an unavailable error for invalid request %s', (request) => {
    const { loadService, errorSpy } = createLoadService();
    expect(() => loadService(request)).toThrow('Unable to load the requested Contoso entity.');
    expect(() => loadService(request)).toThrow(expect.objectContaining({ code: '#N/A' }));
    expect(errorSpy).toHaveBeenCalledWith('Unable to load linked entities:', expect.anything());
  });
});

describe('Runtime Execution Tests - PowerPoint', () => {
  let consoleSpy: jest.SpyInstance;
  let consoleErrorSpy: jest.SpyInstance;

  beforeEach(() => {
    (global as any).PowerPoint = undefined;
    (global as any).Office = undefined;
    consoleSpy = jest.spyOn(console, 'log').mockImplementation(() => {});
    consoleErrorSpy = jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  function prepareSensitivityLabelSample(mockOptions: PowerPointMockOptions = {}, labelId = 'sample-label') {
    const buttonHandlers = new Map<string, Function>();
    const document = createMockDocument(buttonHandlers, { 'label-id': labelId });
    const { mockObject, mockContext } = createPowerPointMock(mockOptions);
    Object.assign(global, { document, PowerPoint: mockObject });
    executeSnippetCode(loadSnippetByPath(
      path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml')
    ));
    return { document, buttonHandlers, mockContext };
  }

  test('PowerPoint: catalog attributes populate active choices and clear stale controls', async () => {
    const { document, buttonHandlers, mockContext } = prepareSensitivityLabelSample();
    const container = document.getElementById('abac-attributes');
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    const controls = container.querySelectorAll('select');
    expect(controls).toHaveLength(1);
    expect(controls[0].name).toBe('Department');
    expect(controls[0].multiple).toBe(false);
    expect(controls[0].options.map(option => option.value)).toEqual(['', 'engineering']);

    await clickButton(buttonHandlers, 'get-catalog-attributes');
    expect(container.querySelectorAll('select')).toHaveLength(1);
    mockContext.sensitivityLabelsCatalog!.getAttributes.mockReturnValue({ value: [] });
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    expect(container.children).toHaveLength(0);
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each(['Success', 'DocumentReadOnly'])('PowerPoint: setting ABAC attributes handles %s', async (status) => {
    const { document, buttonHandlers, mockContext } = prepareSensitivityLabelSample({
      sensitivityLabelUpdateResult: { status },
    });
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    const control = document.getElementById('abac-attributes').querySelectorAll('select')[0];
    control.options[1].selected = true;
    await clickButton(buttonHandlers, 'set-presentation-label-with-attributes');

    const catalog = mockContext.sensitivityLabelsCatalog!;
    expect(catalog.getAttributes).toHaveBeenCalledTimes(2);
    expect(mockContext.presentation.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('sample-label', {
      abacAttributes: [{
        ...catalog.getAttributes.mock.results[1].value.value[0],
        values: [{ displayName: 'Engineering', displayOrder: 1, id: 'engineering', isActive: true }],
      }],
    });
    expect(mockContext.sync).toHaveBeenCalledTimes(5);
    if (status === 'Success') {
      expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label and ABAC attributes to the presentation.');
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    } else {
      expect(consoleErrorSpy).toHaveBeenCalledWith(`The sensitivity label wasn't applied. Status: ${status}`);
    }
  });

  test('PowerPoint: ABAC controls sort active attributes and support multiple values', async () => {
    const { document, buttonHandlers, mockContext } = prepareSensitivityLabelSample();
    const catalog = mockContext.sensitivityLabelsCatalog!;
    const attribute = catalog.getAttributes().value[0];
    const engineering = attribute.values[0];
    catalog.getAttributes.mockClear();
    catalog.getAttributes.mockReturnValue({
      value: [
        { ...attribute, displayName: 'Inactive', isActive: false },
        { ...attribute, displayName: 'Single', displayOrder: 2 },
        {
          ...attribute,
          displayName: 'Multiple',
          displayOrder: 1,
          isMultiValued: true,
          values: [
            { ...engineering, id: 'later', displayOrder: 2 },
            ...attribute.values,
          ],
        },
      ],
    });
    await clickButton(buttonHandlers, 'get-catalog-attributes');
    const controls = document.getElementById('abac-attributes').querySelectorAll('select');
    expect(controls.map(control => control.name)).toEqual(['Multiple', 'Single']);
    expect(controls[0].multiple).toBe(true);
    expect(controls[0].options.map(option => option.value)).toEqual(['engineering', 'later']);
    controls[0].options.forEach(option => { option.selected = true; });
    await clickButton(buttonHandlers, 'set-presentation-label-with-attributes');
    expect(mockContext.presentation.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('sample-label', {
      abacAttributes: [expect.objectContaining({
        displayName: 'Multiple',
        values: [
          expect.objectContaining({ id: 'later' }),
          expect.objectContaining({ id: 'engineering' }),
        ],
      })],
    });
    expect(consoleErrorSpy).not.toHaveBeenCalled();
  });

  test.each([
    'missing-label', 'missing-controls', 'no-selection', 'inactive-value', 'missing-attribute',
    'inactive-attribute', 'multiple-single-values', 'no-capability', 'no-catalog',
  ])(
    'PowerPoint: setting ABAC attributes rejects %s',
    async (scenario) => {
      const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
      const { document, buttonHandlers, mockContext } = prepareSensitivityLabelSample(
        {}, scenario === 'missing-label' ? '' : 'sample-label'
      );
      if (scenario !== 'missing-controls') {
        await clickButton(buttonHandlers, 'get-catalog-attributes');
        const control = document.getElementById('abac-attributes').querySelectorAll('select')[0];
        if (scenario !== 'no-selection') {
          control.options[1].selected = true;
        }
        if (scenario === 'inactive-value') {
          control.options[1].value = 'finance';
        } else if (scenario === 'missing-attribute') {
          mockContext.sensitivityLabelsCatalog!.getAttributes.mockReturnValue({ value: [] });
        } else if (scenario === 'inactive-attribute') {
          const catalog = mockContext.sensitivityLabelsCatalog!;
          catalog.getAttributes.mockReturnValue({
            value: [{ ...catalog.getAttributes().value[0], isActive: false }],
          });
        } else if (scenario === 'multiple-single-values') {
          control.options[0].value = 'finance';
          control.options[0].selected = true;
        } else if (scenario === 'no-capability') {
          mockContext.sensitivityLabelsCatalog!.getLabelingCapabilities = ['LabelingEnabled'];
        } else if (scenario === 'no-catalog') {
          mockContext.sensitivityLabelsCatalog = undefined;
        }
      }
      await clickButton(buttonHandlers, 'set-presentation-label-with-attributes');
      const expectedWarnings: Record<string, string> = {
        'missing-label': 'Get available labels and select a label first.',
        'missing-controls': 'Get catalog attributes and select attribute values first.',
        'no-selection': 'Select at least one ABAC attribute value first.',
        'inactive-value': 'The attribute selections are no longer valid. Get catalog attributes and select values again.',
        'missing-attribute': 'The attribute selections are no longer valid. Get catalog attributes and select values again.',
        'inactive-attribute': 'The attribute selections are no longer valid. Get catalog attributes and select values again.',
        'multiple-single-values': 'The attribute selections are no longer valid. Get catalog attributes and select values again.',
        'no-capability': "ABAC attributes aren't enabled or available for the current user.",
        'no-catalog': "The sensitivity label catalog isn't available.",
      };
      expect(warnSpy).toHaveBeenCalledWith(expectedWarnings[scenario]);
      expect(mockContext.presentation.sensitivityLabel.tryToUpdate).not.toHaveBeenCalled();
      expect(consoleErrorSpy).not.toHaveBeenCalled();
    }
  );

  test.each([
    { labelingCapabilities: ['LabelingEnabled'] },
    { labelingCapabilities: ['LabelingDisabled'] },
    { labelingCapabilities: [] },
  ])('PowerPoint: catalog attributes require ABAC capability ($labelingCapabilities)', async ({ labelingCapabilities }) => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-attributes',
      mockOptions: { labelingCapabilities },
      assertions: ({ mockContext }) => {
        expect(mockContext.sensitivityLabelsCatalog.load).toHaveBeenCalledWith('getLabelingCapabilities');
        expect(mockContext.sync).toHaveBeenCalledTimes(1);
        expect(mockContext.sensitivityLabelsCatalog.getAttributes).not.toHaveBeenCalled();
        expect(warnSpy).toHaveBeenCalledWith("ABAC attributes aren't enabled or available for the current user.");
        expect(consoleSpy).not.toHaveBeenCalled();
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('PowerPoint: catalog attributes report an unavailable catalog', async () => {
    const warnSpy = jest.spyOn(console, 'warn').mockImplementation(() => {});
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelCatalogAvailable: false },
      assertions: ({ mockContext }) => {
        expect(mockContext.sync).not.toHaveBeenCalled();
        expect(warnSpy).toHaveBeenCalledWith("The sensitivity label catalog isn't available.");
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([false, true])('PowerPoint: catalog attributes display plain values (empty: %s)', async (emptyValues) => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-attributes',
      mockOptions: {
        labelingCapabilities: ['AttributeBasedAccessControlEnabled', 'LabelingEnabled'],
        sensitivityLabelAttributeValuesEmpty: emptyValues,
      },
      assertions: ({ mockContext }) => {
        const catalog = mockContext.sensitivityLabelsCatalog;
        expect(catalog.load).toHaveBeenCalledWith('getLabelingCapabilities');
        expect(catalog.getAttributes).toHaveBeenCalledTimes(1);
        expect(mockContext.sync).toHaveBeenCalledTimes(2);
        expect(catalog.load.mock.invocationCallOrder[0]).toBeLessThan(mockContext.sync.mock.invocationCallOrder[0]);
        expect(mockContext.sync.mock.invocationCallOrder[0]).toBeLessThan(catalog.getAttributes.mock.invocationCallOrder[0]);
        expect(catalog.getAttributes.mock.invocationCallOrder[0]).toBeLessThan(mockContext.sync.mock.invocationCallOrder[1]);
        expect(consoleSpy).toHaveBeenCalledWith('Available ABAC attributes:');
        expect(consoleSpy).toHaveBeenCalledWith('ABAC attribute: Department', {
          dataType: 'StringValue',
          dataTypeDescription: 'String',
          displayOrder: 1,
          isActive: true,
          isMultiValued: false,
          values: emptyValues ? [] : [
            { displayName: 'Engineering', displayOrder: 1, id: 'engineering', isActive: true },
            { displayName: 'Finance', displayOrder: 2, id: 'finance', isActive: false },
          ],
        });
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('PowerPoint: an empty attribute catalog reports no attributes', async () => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelAttributesEmpty: true },
      assertions: ({ mockContext }) => {
        expect(mockContext.sensitivityLabelsCatalog.getAttributes).toHaveBeenCalledTimes(1);
        expect(mockContext.sync).toHaveBeenCalledTimes(2);
        expect(consoleSpy).toHaveBeenCalledWith('No ABAC attributes are available in the sensitivity label catalog.');
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { dataType: 'BooleanValue', description: 'Boolean' },
    { dataType: 'DateValue', description: 'Date' },
    { dataType: 'NumberValue', description: 'Number' },
    { dataType: 'StringValue', description: 'String' },
    { dataType: 'Unknown', description: 'Unknown' },
    { dataType: 'FutureValue', description: 'Unrecognized (FutureValue)' },
  ])('PowerPoint: catalog attributes describe $dataType', async ({ dataType, description }) => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-catalog-attributes',
      mockOptions: { sensitivityLabelAttributeDataType: dataType },
      assertions: ({ mockContext }) => {
        expect(mockContext.sensitivityLabelsCatalog.getAttributes).toHaveBeenCalledTimes(1);
        expect(consoleSpy).toHaveBeenCalledWith('ABAC attribute: Department', expect.objectContaining({
          dataType,
          dataTypeDescription: description,
        }));
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { abacEnabled: true, emptyValues: false },
    { abacEnabled: true, emptyValues: true },
    { abacEnabled: false, emptyValues: false },
  ])('PowerPoint: getting a label reads plain ABAC values (enabled: $abacEnabled, empty: $emptyValues)', async ({
    abacEnabled, emptyValues,
  }) => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'get-presentation-label',
      mockOptions: {
        sensitivityLabelAbacEnabled: abacEnabled,
        sensitivityLabelAttributeValuesEmpty: emptyValues,
      },
      assertions: ({ mockContext }) => {
        const getCurrentLabel = mockContext.presentation.sensitivityLabel.getCurrentOrNullObject;
        expect(getCurrentLabel).toHaveBeenCalledTimes(1);
        const currentLabel = getCurrentLabel.mock.results[0].value;
        expect(currentLabel.load).toHaveBeenCalledWith(
          'color,id,isAbacAttributesRequired,isAbacEnabled,isEnabled,name,order,protectionType,siteId,tooltip'
        );
        if (abacEnabled) {
          expect(currentLabel.load).toHaveBeenCalledWith('abacAttributeValues');
        } else {
          expect(currentLabel.load).not.toHaveBeenCalledWith('abacAttributeValues');
        }
        expect(mockContext.sync).toHaveBeenCalledTimes(abacEnabled ? 2 : 1);
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining(
          abacEnabled && !emptyValues
            ? 'ABAC attribute values: Engineering (ID: engineering, order: 1, active: Yes), ' +
              'Finance (ID: finance, order: 2, active: No)'
            : 'ABAC attribute values: None'
        ));
        expect(consoleSpy).toHaveBeenCalledWith(expect.stringContaining('Protection type: No protection'));
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test.each([
    { updateResult: { status: 'Success' }, successful: true },
    { updateResult: { status: 'DocumentReadOnly' }, successful: false },
  ])('PowerPoint: setting a label handles update status $updateResult.status', async ({ updateResult, successful }) => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'preview-apis', 'manage-sensitivity-labels.yaml'),
      buttonId: 'set-presentation-label',
      elementValues: { 'label-id': 'sample-label' },
      mockOptions: { sensitivityLabelUpdateResult: updateResult },
      assertions: ({ mockContext }) => {
        expect(mockContext.presentation.sensitivityLabel.tryToUpdate).toHaveBeenCalledWith('sample-label');
        expect(mockContext.sync).toHaveBeenCalledTimes(1);
        if (successful) {
          expect(consoleSpy).toHaveBeenCalledWith('Applied the sensitivity label to the presentation.');
          expect(consoleErrorSpy).not.toHaveBeenCalled();
        } else {
          expect(consoleErrorSpy).toHaveBeenCalledWith(
            `The sensitivity label wasn't applied. Status: ${updateResult.status}`
          );
          expect(consoleSpy).not.toHaveBeenCalled();
        }
      },
    });
  });

  test('PowerPoint: basic-api-call-ts executes without runtime errors', async () => {
    await runPowerPointSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'basics', 'basic-api-call-ts.yaml'),
      assertions: ({ mockContext, mockShapes }) => {
        // Verify PowerPoint.run was called
        expect(mockContext).toBeDefined();

        // Verify slide operations
        expect(mockContext.presentation.slides.getItemAt).toHaveBeenCalledWith(0);
        expect(mockShapes.addTextBox).toHaveBeenCalledWith('Hello!', expect.any(Object));
        expect(mockContext.sync).toHaveBeenCalled();

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });

  test('PowerPoint: basic-common-api-call executes without runtime errors', async () => {
    await runCommonApiSnippetTest({
      snippetPath: path.join('samples', 'powerpoint', 'basics', 'basic-common-api-call.yaml'),
      assertions: ({ Office }) => {
        // Verify Common API was called
        expect(Office.context.document.getSelectedDataAsync).toHaveBeenCalled();

        // Verify console output
        expect(consoleSpy).toHaveBeenCalled();

        // Verify no errors were logged
        expect(consoleErrorSpy).not.toHaveBeenCalled();
      },
    });
  });
});
