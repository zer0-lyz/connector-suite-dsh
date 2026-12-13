import { test } from 'node:test';
import assert from 'node:assert/strict';
import { isWellFormedXml } from './xmlValidate.js';

test('accepts XML 1.0 Unicode names and properly separated attributes', () => {
  for (const xml of [
    '<根 属性="值" 名称="&#x9;&#10;&#xD;&#x20;&#x10FFFF;">文本</根>',
    '<𐀀 a="1"\tb="2"/>', '<á x="&amp;"/>',
    '\uFEFF<?xml version="1.0" encoding="UTF-8" standalone="yes"?><根/>',
    '<a><!-- <!DOCTYPE sample> --><![CDATA[<!ENTITY x>]]><?处理 内容?></a>',
    '<a x="1" />', '<jsplugins><!----></jsplugins>',
  ]) assert.equal(isWellFormedXml(xml), true, xml);
});

test('rejects malformed attributes, character references and comments', () => {
  for (const xml of [
    '<a x="1"y="2"/>', '<a x="1" x="2"/>',
    '<a>&#0;</a>', '<a>&#x1F;</a>', '<a>&#xD800;</a>', '<a>&#xFFFE;</a>',
    '<a>&#x110000;</a>', '<a x="&#11;"/>', '<a>&#X20;</a>', '<a>&foo;</a>',
    '<a><!-- bad--comment --></a>', '<a><!-- bad---></a>',
    '<a>\u0001</a>', '<a x="\uD800"/>', '<a><![CDATA[\uFFFF]]></a>',
    '\u00A0<a/>', '<1根/>', '<a><b></a>', '<a/> <b/>',
  ]) assert.equal(isWellFormedXml(xml), false, JSON.stringify(xml));
});

test('rejects DTDs, entity declarations and malformed processing instructions', () => {
  for (const xml of [
    '<!DOCTYPE a><a/>', '<!DOCTYPE a SYSTEM "file:///secret"><a/>',
    '<!DOCTYPE a [<!ENTITY x "value">]><a>&x;</a>', '<!ENTITY x "value"><a/>',
    '<??><a/>', '<?123?><a/>', '<?XML?><a/>', '<a><?xml version="1.0"?></a>',
    ' <?xml version="1.0"?><a/>', '<?xml version="1.1"?><a/>',
    '<?xml?><a/>', '<?xml version="1.0" version="1.0"?><a/>',
  ]) assert.equal(isWellFormedXml(xml), false, xml);
});
