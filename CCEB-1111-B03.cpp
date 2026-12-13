#include <algorithm>
#include <iostream>
#include <string>

/*
 * CCEB-1111-B03 整數反印
 *
 * 讀入整數（可多筆，讀到 EOF），保留符號，把絕對值的十進位數字反轉後，
 * 以數值形式印出（反轉後的前導零不輸出）。
 *
 * 以字串處理，避免 long long 取絕對值溢位，以及反轉後超過 long long 範圍。
 */

static void printReversed(const std::string &token) {
    std::size_t start = 0;
    bool negative = false;

    if (!token.empty() && token[0] == '-') {
        negative = true;
        start = 1;
    } else if (!token.empty() && token[0] == '+') {
        start = 1;
    }

    while (start + 1 < token.size() && token[start] == '0') {
        ++start;
    }

    std::string digits = token.substr(start);
    bool nonzero = false;
    for (char c : digits) {
        if (c != '0') {
            nonzero = true;
            break;
        }
    }
    if (!nonzero) {
        std::cout << 0 << '\n';
        return;
    }

    std::reverse(digits.begin(), digits.end());
    std::size_t first = digits.find_first_not_of('0');
    if (negative) {
        std::cout << '-';
    }
    std::cout << digits.substr(first) << '\n';
}

int main() {
    std::ios::sync_with_stdio(false);
    std::cin.tie(nullptr);

    std::string token;
    while (std::cin >> token) {
        printReversed(token);
    }
    return 0;
}
