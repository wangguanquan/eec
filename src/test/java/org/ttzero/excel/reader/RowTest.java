/*
 * Copyright (c) 2017-2026, guanquan.wang@hotmail.com All Rights Reserved.
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

package org.ttzero.excel.reader;

import org.junit.Test;

import static org.ttzero.excel.reader.Row.testNumberType;
import static org.junit.Assert.assertEquals;

/**
 * testNumberType 方法测试
 *
 * <p>返回值含义:</p>
 * <ul>
 *   <li>-1: 不是数字</li>
 *   <li>0: 空字符数组（a == b）</li>
 *   <li>1: int 类型（纯整数，长度 < 10）</li>
 *   <li>2: long 类型（纯整数，长度 >= 10）</li>
 *   <li>3: double/decimal 类型（含小数点或科学计数法）</li>
 * </ul>
 *
 * @author guanquan.wang on 2026-11-19
 */
public class RowTest {

    // ==================== 空输入测试 ====================

    @Test
    public void testEmptyInput() {
        // a == b，空范围
        char[] cb = "123".toCharArray();
        assertEquals(0, testNumberType(cb, 0, 0));
        assertEquals(0, testNumberType(cb, 2, 2));
    }

    // ==================== 单字符测试 ====================

    @Test
    public void testSingleDigit() {
        // 单个数字字符 -> int (1)
        assertEquals(1, testNumberType("5".toCharArray(), 0, 1));
        assertEquals(1, testNumberType("0".toCharArray(), 0, 1));
        assertEquals(1, testNumberType("9".toCharArray(), 0, 1));
    }

    @Test
    public void testSingleNonDigit() {
        // 单个非数字字符 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("a".toCharArray(), 0, 1));
        assertEquals(-1, testNumberType("-".toCharArray(), 0, 1));
        assertEquals(-1, testNumberType(".".toCharArray(), 0, 1));
    }

    // ==================== 整数测试 (返回 1) ====================

    @Test
    public void testPositiveInteger() {
        // 正整数，长度 < 10 -> int (1)
        assertEquals(1, testNumberType("123".toCharArray(), 0, 3));
        assertEquals(1, testNumberType("0".toCharArray(), 0, 1));
        assertEquals(1, testNumberType("99999".toCharArray(), 0, 5));
    }

    @Test
    public void testNegativeInteger() {
        // 负整数，长度 < 10（不含负号） -> int (1)
        assertEquals(1, testNumberType("-123".toCharArray(), 0, 4));
        assertEquals(1, testNumberType("-1".toCharArray(), 0, 2));
    }

    @Test
    public void testNineDigitInteger() {
        // 9位整数（不含负号） -> int (1)
        assertEquals(1, testNumberType("123456789".toCharArray(), 0, 9));
    }

    // ==================== Long 测试 (返回 2) ====================

    @Test
    public void testTenDigitInteger() {
        // 10位整数 -> long (2)
        assertEquals(2, testNumberType("1234567890".toCharArray(), 0, 10));
    }

    @Test
    public void testLargeInteger() {
        // 超大整数 -> long (2)
        assertEquals(2, testNumberType("123456789012345".toCharArray(), 0, 15));
    }

    @Test
    public void testNegativeLong() {
        // 负的长整数 -> long (2)
        assertEquals(2, testNumberType("-1234567890".toCharArray(), 0, 11));
    }

    // ==================== 小数测试 (返回 3) ====================

    @Test
    public void testDecimal() {
        // 含小数点的数字 -> double/decimal (3)
        assertEquals(3, testNumberType("3.14".toCharArray(), 0, 4));
        assertEquals(3, testNumberType("0.5".toCharArray(), 0, 3));
        assertEquals(3, testNumberType("123.456".toCharArray(), 0, 7));
    }

    @Test
    public void testNegativeDecimal() {
        // 负小数 -> double/decimal (3)
        assertEquals(3, testNumberType("-3.14".toCharArray(), 0, 5));
    }

    @Test
    public void testDecimalStartWithDot() {
        // 以小数点开头，如 .5
        // j=0, 循环后 b-j=2, dotIdx=0 >= 0 -> 返回 3 (double)
        // ".5" 是合法的小数表示
        assertEquals(3, testNumberType(".5".toCharArray(), 0, 2));
    }

    @Test
    public void testDecimalEndWithDot() {
        // 以小数点结尾，如 "3."
        // 这是合法的数字格式，有小数点 -> 3
        assertEquals(3, testNumberType("3.".toCharArray(), 0, 2));
    }

    // ==================== 科学计数法测试 (返回 3) ====================

    @Test
    public void testScientificNotation() {
        // 科学计数法 -> double/decimal (3)
        // 注意: "1e10" 和 "1E10" 由于 eIdx=1, eIdx > 1 为 false，当前返回 1(int)
        // 这是已知缺陷(eIdx > 1 应为 eIdx >= 0)，期望返回 3
        assertEquals(3, testNumberType("1e10".toCharArray(), 0, 4));
        assertEquals(3, testNumberType("1E10".toCharArray(), 0, 4));
        // 含小数点的科学计数法正常工作(dotIdx >= 0 优先判断)
        assertEquals(3, testNumberType("1.5e10".toCharArray(), 0, 6));
        assertEquals(3, testNumberType("1.5E10".toCharArray(), 0, 6));
    }

    @Test
    public void testScientificNotationWithSign() {
        // 带符号的指数
        // "1e+10" 和 "1e-10": eIdx=1, eIdx > 1 为 false, 当前返回 1(int)
        // 这是已知缺陷，期望返回 3
        assertEquals(3, testNumberType("1e+10".toCharArray(), 0, 5));
        assertEquals(3, testNumberType("1e-10".toCharArray(), 0, 5));
    }

    @Test
    public void testScientificNotationWithDecimal() {
        // 带小数的科学计数法
        assertEquals(3, testNumberType("3.14e2".toCharArray(), 0, 6));
        assertEquals(3, testNumberType("3.14E-2".toCharArray(), 0, 7));
    }

    // ==================== 非数字测试 (返回 -1) ====================

    @Test
    public void testNonNumber() {
        // 包含字母的字符串 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("abc".toCharArray(), 0, 3));
        assertEquals(-1, testNumberType("12a".toCharArray(), 0, 3));
        assertEquals(-1, testNumberType("a12".toCharArray(), 0, 3));
    }

    @Test
    public void testMultipleDots() {
        // 多个小数点 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("1.2.3".toCharArray(), 0, 5));
    }

    @Test
    public void testMultipleE() {
        // 多个 e/E -> 不是数字 (-1)
        assertEquals(-1, testNumberType("1e2e3".toCharArray(), 0, 5));
    }

    @Test
    public void testDotAfterE() {
        // e 后面出现小数点 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("1e2.3".toCharArray(), 0, 5));
    }

    @Test
    public void testEAtEnd() {
        // e 在末尾 -> 不是数字 (-1)
        // i + 1 > b 检查
        assertEquals(-1, testNumberType("1e".toCharArray(), 0, 2));
    }

    @Test
    public void testEWithOnlySign() {
        // e 后面只有符号 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("1e+".toCharArray(), 0, 3));
        assertEquals(-1, testNumberType("1e-".toCharArray(), 0, 3));
    }

    @Test
    public void testSignAfterEWithNoDigit() {
        // e+ 后面没有数字 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("1e+".toCharArray(), 0, 3));
    }

    @Test
    public void testSpecialCharacters() {
        // 特殊字符 -> 不是数字 (-1)
        assertEquals(-1, testNumberType("12 34".toCharArray(), 0, 5));
        assertEquals(-1, testNumberType("12,34".toCharArray(), 0, 5));
        assertEquals(-1, testNumberType("12$34".toCharArray(), 0, 5));
    }

    // ==================== 边界测试 ====================

    @Test
    public void testZero() {
        assertEquals(1, testNumberType("0".toCharArray(), 0, 1));
    }

    @Test
    public void testNegativeZero() {
        assertEquals(1, testNumberType("-0".toCharArray(), 0, 2));
    }

    @Test
    public void testIntMaxValue() {
        // Integer.MAX_VALUE = 2147483647 (10位) -> long (2)
        assertEquals(2, testNumberType("2147483647".toCharArray(), 0, 10));
    }

    @Test
    public void testIntMinValue() {
        // Integer.MIN_VALUE = -2147483648 (带负号11位, 数字部分10位) -> long (2)
        assertEquals(2, testNumberType("-2147483648".toCharArray(), 0, 11));
    }

    @Test
    public void testLongMaxValue() {
        // Long.MAX_VALUE = 9223372036854775807 (19位) -> long (2)
        assertEquals(2, testNumberType("9223372036854775807".toCharArray(), 0, 19));
    }

    @Test
    public void testPartialRange() {
        // 测试部分范围
        char[] cb = "abc123def".toCharArray();
        assertEquals(1, testNumberType(cb, 3, 6)); // "123"
    }

    @Test
    public void testPartialRangeDecimal() {
        // 测试部分范围的小数
        char[] cb = "abc3.14def".toCharArray();
        assertEquals(3, testNumberType(cb, 3, 7)); // "3.14"
    }

    // ==================== 缺陷相关测试 ====================

    /**
     * 缺陷1: 负号后紧跟小数点的情况
     * 输入 "-.5"，负号后 j 指向 '.'，循环结束后 b-j==1 且 dotIdx>=0，返回 -1
     * 这与 ".5" 的处理一致，但 "-.5" 在某些场景下是合法的数字表示
     */
    @Test
    public void testNegativeDecimalStartingWithDot() {
        // "-.5" -> 负号后 j 指向 '.'，b-j=2, dotIdx>=0
        // b - j == 2, 不会触发 b-j==1 的检查，进入最后的判断
        // dotIdx >= 0 -> 返回 3
        // 但实际上 "-." 后面只有1位数字，j指向'.'，b-j=2
        // 让我们仔细分析: cb=['-','.','5'], a=0, b=3
        // i=0: cb[0]='-' -> i++ => i=1
        // j=1
        // i=1: cb[1]='.' -> dotIdx=1, i=2
        // i=2: cb[2]='5' -> continue, i=3
        // b-j = 3-1 = 2, dotIdx=1 >=0 -> 不满足 b-j==1
        // dotIdx >= 0 -> 返回 3
        assertEquals(3, testNumberType("-.5".toCharArray(), 0, 3));
    }

    /**
     * 缺陷2: eIdx 的初始值和判断条件不一致
     * eIdx 初始化为 -1，但检查 e 重复时用 eIdx > 0
     * 这意味着如果 e 出现在索引 0 的位置，eIdx=0 不会被检测为重复
     * 不过由于前面有负号检查和数字检查，e 在索引0的情况:
     *   - 如果第一个字符就是 'e'：i=0, c='e', eIdx=0, 但 i==1 检查 (i == 1)
     *     这里 i 已经自增到1了，所以 i==1 为 true，返回 -1
     *   所以 e 在第一个位置会被 i==1 检查拦截
     *   但如果输入 "-e1"，负号后 i=1, c='e', i=2, i==1 为 false
     *   eIdx=0, 但 eIdx > 0 为 false，不会检测为重复
     *   不过后续 e 后面必须有数字，所以 "-e1" 会继续处理
     *   cb[2]='1' 是数字，循环结束
     *   最后判断: dotIdx=-1, eIdx=0, eIdx > 1 为 false
     *   b - j = 3 - 1 = 2, 不 >= 10, 所以返回 1 (int)
     *   但 "-e1" 不是合法数字！
     */
    @Test
    public void testNegativeE() {
        // "-e1" 不是合法数字，负号后紧跟 e，e 前无数字
        assertEquals(-1, testNumberType("-e1".toCharArray(), 0, 3));
    }

    /**
     * 缺陷3: e 后面指数部分只有符号没有数字
     * 例如 "1e-" 只有3个字符
     * i 指向 'e' 后: eIdx 设置, i+1 > b 检查通过(3+1>3 false)
     * 然后读取 cb[i++] = '-', i 变成 3
     * 检查 i+1 > b => 4 > 3 true, 返回 -1
     * 这是正确的
     */
    @Test
    public void testEWithSignAtEnd() {
        assertEquals(-1, testNumberType("1e-".toCharArray(), 0, 3));
        assertEquals(-1, testNumberType("1e+".toCharArray(), 0, 3));
    }

    /**
     * 缺陷4: eIdx > 1 的判断问题
     * 当 e 出现在索引 1 的位置时，eIdx=1，eIdx > 1 为 false
     * 这意味着 "1e2" 中 eIdx=1，eIdx > 1 为 false
     * 但 dotIdx < 0，所以返回 b-j >= 10 ? 2 : 1
     * b-j = 3-0 = 3，返回 1 (int)
     * 但 "1e2" 应该返回 3 (double)，因为它是科学计数法
     * 
     * 等等，让我重新分析：
     * "1e2": cb=['1','e','2'], a=0, b=3
     * i=0, j=0: cb[0]='1' -> continue, i=1
     * i=1: cb[1]='e' -> eIdx > 0? eIdx=-1, 不满足. i==1? 是! 返回 -1
     * 
     * 啊，i==1 的检查！当 e 出现在位置 1 时，i 已经自增到 2
     * 不对，让我重新看代码:
     * char c = cb[i++]; 此时 c='e', i=2
     * if (c == 'e' || c == 'E') {
     *     if (eIdx > 0 || i == 1) return -1;
     * 这里 i 已经是 2 了，i==1 为 false
     * eIdx = i - 1 = 1
     * 
     * 所以 "1e2" 的 eIdx=1
     * 最后: dotIdx=-1, eIdx=1, eIdx > 1 为 false
     * 返回 b-j >= 10 ? 2 : 1，b-j=3，返回 1
     * 
     * 这是一个 BUG！ "1e2" 应该返回 3 (科学计数法是 double)
     * 但由于 eIdx > 1 的判断，eIdx=1 时不会触发返回 3
     */
    @Test
    public void testScientificNotationEAtIndex1() {
        // "1e2" -> 科学计数法，应返回 3 (double)
        assertEquals(3, testNumberType("1e2".toCharArray(), 0, 3));
    }

    /**
     * 对比: e 出现在索引 2 及之后时正常工作
     * "12e3" -> eIdx=2, eIdx > 1 为 true, 返回 3
     */
    @Test
    public void testScientificNotationEAtIndex2() {
        assertEquals(3, testNumberType("12e3".toCharArray(), 0, 4));
    }

    /**
     * 缺陷5: 负号后紧跟 e 的情况
     * "-e5" -> 负号后 i=1, c='e', i=2
     * i==1? 否(i=2). eIdx=0
     * 然后 cb[i++]='5', i=3, 是数字
     * 循环结束
     * dotIdx=-1, eIdx=0, eIdx > 1 为 false
     * b - j = 3 - 1 = 2, 返回 1 (int)
     * 但 "-e5" 不是合法数字
     * 
     * 实际上让我再仔细看:
     * "-e5": cb=['-','e','5'], a=0, b=3
     * i=0: cb[0]='-' -> i=1
     * j=1
     * i=1: c=cb[1]='e', i=2
     *   eIdx > 0? -1 > 0 否. i == 1? 2 == 1 否.
     *   eIdx = i - 1 = 1
     *   i + 1 > b? 3 > 3 否
     *   c = cb[i++] = cb[2] = '5', i=3
     *   c == '-' || c == '+'? 否. c < '0' || c > '9'? 否('5'是数字)
     * i=3: i < b? 3 < 3 否, 退出循环
     * 
     * dotIdx=-1, eIdx=1, eIdx > 1? 否
     * b - j = 3 - 1 = 2, 不 >= 10
     * 返回 1 (int)
     * 
     * 但 "-e5" 不是合法数字！负号后应该跟数字，不能直接跟 e
     */
    @Test
    public void testNegativeEFollowedByDigit() {
        // "-e5" 不是合法数字，负号后紧跟 e，e 前无数字
        assertEquals(-1, testNumberType("-e5".toCharArray(), 0, 3));
    }

    /**
     * 补充: 纯小数点 "." 的情况
     * b - j == 1 && dotIdx >= 0 -> 返回 -1
     */
    @Test
    public void testOnlyDot() {
        assertEquals(-1, testNumberType(".".toCharArray(), 0, 1));
    }

    /**
     * 补充: 多个负号
     * "--1" -> 第一个字符 '-'，i=1
     * cb[1]='-' -> 不是数字、不是'.'、不是'e' -> 返回 -1
     */
    @Test
    public void testMultipleMinus() {
        assertEquals(-1, testNumberType("--1".toCharArray(), 0, 3));
    }

    /**
     * 补充: 正号不支持
     * "+1" -> cb[0]='+', 不是'-'，进入循环
     * '+' 不是数字、不是'.'、不是'e' -> 返回 -1
     */
    @Test
    public void testPlusSign() {
        assertEquals(-1, testNumberType("+1".toCharArray(), 0, 2));
    }

    /**
     * 补充: "0.0" 小数
     */
    @Test
    public void testZeroDecimal() {
        assertEquals(3, testNumberType("0.0".toCharArray(), 0, 3));
    }

    /**
     * 补充: 科学计数法中 e 后面跟负号和数字
     */
    @Test
    public void testScientificNotationWithNegativeExponent() {
        assertEquals(3, testNumberType("1.5e-10".toCharArray(), 0, 7));
    }

    /**
     * 补充: 科学计数法中 e 后面跟正号和数字
     */
    @Test
    public void testScientificNotationWithPositiveExponent() {
        assertEquals(3, testNumberType("1.5e+10".toCharArray(), 0, 7));
    }

    /**
     * 补充: 仅 e 字符
     */
    @Test
    public void testOnlyE() {
        assertEquals(-1, testNumberType("e".toCharArray(), 0, 1));
    }

    /**
     * 补充: "e1" e 开头
     * i=0, c='e', i=1
     * eIdx > 0? 否. i == 1? 是! 返回 -1
     */
    @Test
    public void testEStart() {
        assertEquals(-1, testNumberType("e1".toCharArray(), 0, 2));
    }

    /**
     * 补充: 十位整数边界
     * 9位数字 -> int(1), 10位数字 -> long(2)
     */
    @Test
    public void testIntLongBoundary() {
        // 9位 -> int
        assertEquals(1, testNumberType("123456789".toCharArray(), 0, 9));
        // 10位 -> long
        assertEquals(2, testNumberType("1234567890".toCharArray(), 0, 10));
    }

    /**
     * 补充: 负号对 long 判断的影响
     * "-1234567890" 11位（含负号），数字部分10位
     * b - j = 11 - 1 = 10 >= 10 -> long(2)
     */
    @Test
    public void testNegativeLongBoundary() {
        assertEquals(2, testNumberType("-1234567890".toCharArray(), 0, 11));
    }

    /**
     * 补充: 负号对 int 判断的影响
     * "-123456789" 10位（含负号），数字部分9位
     * b - j = 10 - 1 = 9 < 10 -> int(1)
     */
    @Test
    public void testNegativeIntBoundary() {
        assertEquals(1, testNumberType("-123456789".toCharArray(), 0, 10));
    }
}