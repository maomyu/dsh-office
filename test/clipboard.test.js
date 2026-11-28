import test from 'node:test'
import assert from 'node:assert/strict'
import { parseTSV, copyRange, pasteEdits } from '../src/client/clipboard.js'
test('clipboard preserves tabs, quotes, newlines, blank cells and CRLF',()=>{
 assert.deepEqual(parseTSV('1\t"a\tb"\r\n"a""b"\t"two\nlines"\r\n'),[['1','a\tb'],['a"b','two\nlines']])
 const copied=copyRange({A1:{input:'a\tb'},B1:{input:'a"b'},A2:{input:'two\nlines'}},'A1:B2');assert.deepEqual(parseTSV(copied.text),[['a\tb','a"b'],['two\nlines','']])
})
test('internal copy moves relative formula refs; external paste leaves formulas as supplied',()=>{
 const copied=copyRange({A1:{input:'=SUM(B1:$C$2)'}},'A1');assert.equal(pasteEdits(copied.text,'A3',copied)[0].value,'=SUM(B3:$C$2)');assert.equal(pasteEdits(copied.text,'A3')[0].value,copied.text)
 assert.throws(()=>pasteEdits('1\t2','XFD1'))
})
