const ExcelJS = verquire('exceljs');

describe('CSV writer formula injection', () => {
  function buildWorkbook() {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('sheet');
    ws.addRow(['=1+1', '+1', '-1+2', '@SUM(A1)', '\tcmd', '\rcmd', 'safe', 'a=b']);
    ws.addRow([-5, 42, true, new Date(Date.UTC(2020, 0, 1))]);
    ws.addRow([
      {text: '=HYPERLINK("x")', hyperlink: '=HYPERLINK("y")'},
      {text: '+text', hyperlink: undefined},
      {formula: 'A1', result: '=evil'},
      {formula: 'A1', result: 7},
      {error: '-err'},
    ]);
    return wb;
  }

  it('neutralizes formula triggers in all string branches by default', async () => {
    const out = (await buildWorkbook().csv.writeBuffer({
      dateUTC: true,
      formatterOptions: {quoteColumns: false, quoteHeaders: false},
    })).toString();
    const lines = out.split('\n');
    expect(lines[0].startsWith('\'=1+1,\'+1,\'-1+2,\'@SUM(A1),\'\tcmd,"\'\rcmd",safe,a=b')).to.equal(
      true
    );
    // genuine numbers, booleans and dates are untouched
    expect(lines[1]).to.equal('-5,42,true,2020-01-01T00:00:00Z');
    // hyperlink, text, formula result (string), numeric result, error
    expect(lines[2]).to.equal('"\'=HYPERLINK(""y"")",\'+text,\'=evil,7,\'-err');
  });

  it('can be disabled with escapeFormulae: false', async () => {
    const out = (await buildWorkbook().csv.writeBuffer({
      escapeFormulae: false,
      dateUTC: true,
    })).toString();
    expect(out).to.contain('=1+1,+1,-1+2,@SUM(A1)');
    expect(out).to.not.contain('\'=');
  });
});
