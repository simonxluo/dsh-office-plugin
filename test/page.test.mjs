import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { readCsvPage } from '../lib/lib/csv.js'

test('logical records, escaped quotes, CRLF, UTF-8 and chunk boundaries', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'office-page-'))
  t.after(() => rm(dir, { recursive: true, force: true }))
  const path = join(dir, 'data.csv')
  const long = 'x'.repeat(65534)
  for (const [raw, all] of [
    ['', []],
    ['\n""\r\n,\r\n', ['\t']],
    ['甲;乙\r\n"第\n二";"abc""d"\n\n;c\r\n"z"', ['甲\t乙', '第\n二\tabc"d', '\tc', 'z']],
    ['a|b\n1|2\n3|4', ['a\tb', '1\t2', '3\t4']],
    ['"' + long + '""中",尾\r\n一,二', [long + '"中\t尾', '一\t二']],
    ['a\tb\n', ['a\tb']],
    ['a,'.repeat(50000) + '\n\n"c,d",e\n', ['a\t'.repeat(50000), 'c,d\te']],
  ]) {
    await writeFile(path, raw)
    for (const [offset, limit, max] of [[0, 500, 120000], [0, 1, 3], [1, 2, 55], [2, 1, 1], [100, 1, 50]]) {
      const page = all.slice(offset, offset + limit).join('\n')
      assert.deepEqual(await readCsvPage(path, undefined, offset, limit, max), {
        totalRows: all.length,
        text: page.slice(0, max),
        truncated: page.length > max || all.length > offset + limit,
      })
    }
  }
})

test('sparse worksheet preserves gaps and rejects oversized styles before modifying the file',async t=>{
 const {writeWorkbook,readWorkbook,editWorkbook}=await import('../lib/lib/xlsx.js')
 const dir=await mkdtemp(join(tmpdir(),'office-sparse-'))
 t.after(()=>rm(dir,{recursive:true,force:true}))
 const path=join(dir,'test.xlsx')
 await writeWorkbook(path,[{rows:[['a',null,'c'],[],['d']]}])
 const old=await readWorkbook(path,undefined,0,10)
 assert.equal(old.text,'[Sheet: Sheet1]\na\t\tc\n\nd')
 await assert.rejects(editWorkbook(path,[{op:'set_style',range:'A1:XFD1048576',style:{bold:true}}]),/25 万/)
 assert.deepEqual(await readWorkbook(path,undefined,0,10),old)
})
