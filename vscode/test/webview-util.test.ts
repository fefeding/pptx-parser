import { describe, it, expect } from 'vitest';
import { replaceAllText } from '../src/webview/util';

describe('查找替换（大小写不敏感）', () => {
  it('搜索 hello 能替换 Hello / HELLO 的所有出现', () => {
    expect(replaceAllText('Hello, hello and HELLO', 'hello', 'hi'))
      .toBe('hi, hi and hi');
  });

  it('查询中的正则元字符按字面量匹配', () => {
    expect(replaceAllText('a.b aXb', 'a.b', 'Z')).toBe('Z aXb');
  });

  it('空查询不改变文本', () => {
    expect(replaceAllText('anything', '', 'x')).toBe('anything');
  });

  it('替换串中的 $& / $1 按字面量写入', () => {
    expect(replaceAllText('a-b', 'a', '$&!')).toBe('$&!-b');
    expect(replaceAllText('abc', 'b', '$1')).toBe('a$1c');
  });
});
