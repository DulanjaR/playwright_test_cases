const { test, expect } = require('@playwright/test');
const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// Configuration
const CONFIG = {
  url: 'https://www.swifttranslator.com/',
  timeouts: {
    pageLoad: 2000,
    afterClear: 1000,
    translation: 3000,
    betweenTests: 2000
  },
  selectors: {
    inputField: 'Input Your Singlish Text Here.',
    outputContainer: 'div.w-full.h-80.p-3.rounded-lg.ring-1.ring-slate-300.whitespace-pre-wrap'
  }
};

// TEST_DATA extracted from working sheet attachment
const TEST_DATA = {
  positive: [
    {
      tcId: 'Pos_Fun_0001',
      name: 'convert simple present tense statement',
      input: 'mama vaeda karanavaa',
      expected: 'මම වැඩ කරනවා'
    },
    {
      tcId: 'Pos_Fun_0002',
      name: 'Convert compound sentence with conjunction',
      input: 'mama kanna yanavaa iita passe paadam karanavaa',
      expected: 'මම කන්න යනවා ඉතා පස්සේ පාඩම් කරනවා'
    },
    {
      tcId: 'Pos_Fun_0003',
      name: 'Casual greeting converstion',
      input: 'Moko venne ?',
      expected: 'මොකො වෙන්නෙ ?'
    },
    {
      tcId: 'Pos_Fun_0004',
      name: 'Compund casual greeting converstion',
      input: 'Adoo machan kohomadha ? Mokoo venne ?',
      expected: 'අඩෝ මචන් කොහොමද ? මොකෝ වෙන්නෙ ?'
    },
    {
      tcId: 'Pos_Fun_0005',
      name: 'Convert interrogative sentence with condition',
      input: 'kavadhadha enne inne ? Edhdhi kiyanna.',
      expected: 'කවදද එන්නෙ ඉන්නේ ? එද්දි කියන්න.'
    },
    {
      tcId: 'Pos_Fun_0006',
      name: 'Convert imperative command',
      input: 'Poddak inna',
      expected: 'පොඩ්ඩක් ඉන්න'
    },
    {
      tcId: 'Pos_Fun_0007',
      name: 'Convert positive affirmative statement',
      input: 'Api eka karanava',
      expected: 'අපි එක කරනවා'
    },
    {
      tcId: 'Pos_Fun_0008',
      name: 'Convert negaive statement',
      input: 'Mama enne naehae',
      expected: 'මම එන්නෙ නැහැ'
    },
    {
      tcId: 'Pos_Fun_0009',
      name: 'Convert polite question',
      input: 'karuNaakarala Mata Udhavvak karanna puluvandha?',
      expected: 'කරුණාකරල මට උදව්වක් කරන්න පුලුවන්ද?'
    },
    {
      tcId: 'Pos_Fun_0010',
      name: 'Convert traditional greeting',
      input: 'Suba Udhaesanak!',
      expected: 'සුබ උදැසනක්!'
    },
    {
      tcId: 'Pos_Fun_0011',
      name: 'Convert repeated word for emphasis',
      input: 'chuttak chuttak balanna maa dhihaa',
      expected: 'චුට්ටක් චුට්ටක් බලන්න මා දිහා'
    },
    {
      tcId: 'Pos_Fun_0012',
      name: 'Convert informal command',
      input: 'oya enne',
      expected: 'ඔය එන්නේ'
    },
    {
      tcId: 'Pos_Fun_0013',
      name: 'Convert multi-word collocation',
      input: 'gihin enna',
      expected: 'ගිහින් එන්න'
    },
    {
      tcId: 'Pos_Fun_0014',
      name: 'Convert past tense statement',
      input: 'mama iiye gedhara giyaa',
      expected: 'මම ඊයෙ ගෙදර ගියා'
    },
    {
      tcId: 'Pos_Fun_0015',
      name: 'Convert future tense statement',
      input: 'api heta yamu',
      expected: 'අපි හෙට යමු'
    },
    {
      tcId: 'Pos_Fun_0016',
      name: 'Convert sentence with singular pronoun',
      input: 'eyaa gedhara innee',
      expected: 'එයා ගෙදර ඉන්නේ'
    },
    {
      tcId: 'Pos_Fun_0017',
      name: 'Convert sentence with plural pronoun',
      input: 'eyaala enavaa',
      expected: 'එයාල එනවා'
    },
    {
      tcId: 'Pos_Fun_0018',
      name: 'Convert sentence with English technical terms',
      input: 'mata WhatsApp message ekak evanna',
      expected: 'මට WhatsApp message එකක් එවන්න'
    },
    {
      tcId: 'Pos_Fun_0019',
      name: 'Convert sentence with place name',
      input: 'api Colombo yanna hadhannee',
      expected: 'අපි කොළඹ යන්න හදන්නේ'
    },
    {
      tcId: 'Pos_Fun_0020',
      name: 'Convert sentence with abbreviation',
      input: 'magee NIC eka dhenna',
      expected: 'මගේ NIC එක දෙන්න'
    },
    {
      tcId: 'Pos_Fun_0021',
      name: 'Convert sentence with exclamation mark',
      input: 'aayu boho veevaa!',
      expected: 'ආයු බොහො වේවා!'
    },
    {
      tcId: 'Pos_Fun_0022',
      name: 'Convert sentence with currency format',
      input: 'magee Rs. 500 dhenna',
      expected: 'මගේ Rs. 500 දෙන්න'
    },
    {
      tcId: 'Pos_Fun_0023',
      name: 'Convert input with multiple spaces',
      input: 'mama    gedhara    yanavaa',
      expected: 'මම    ගෙදර    යනවා'
    },
    {
      tcId: 'Pos_Fun_0024',
      name: 'Convert long paragraph input',
      input: 'dhitvaa suLi kuNaatuva samaGa aethi vuu gQQvathura saha naayayaeem heethuven maarga sQQvarDhana aDhikaariya sathu maarga kotas 430k vinaashayata pathva aethi athara,  ehi samastha dhiga pramaaNaya kiloomiitar 300k pamaNa vana bava pravaahana,mahaamaarga saha naagarika sQQvarDhana amaathYa bimal rathnaayaka saDHahan kaLeeya.',
      expected: 'දිට්වා සුළි කුණාටුව සමඟ ඇති වූ ගංවතුර සහ නායයෑම් හේතුවෙන් මාර්ග සංවර්ධන අධිකාරිය සතු මාර්ග කොටස් 430ක් විනාශයට පත්ව ඇති අතර,  එහි සමස්ත දිග ප්‍රමාණය කිලෝමීටර් 300ක් පමණ වන බව ප්‍රවාහන,මහාමාර්ග සහ නාගරික සංවර්ධන අමාත්‍ය බිමල් රත්නායක සඳහන් කළේය.'
    }
  ],
  negative: [
    {
      tcId: 'Neg_Fun_0001',
      name: 'Convert joined words without spacing',
      input: 'mamakadeetayanavaa',
      expected: 'මමකඩේටයනවා'
    },
    {
      tcId: 'Neg_Fun_0002',
      name: 'Convert complex slang expression',
      input: 'adoo vaedak baaragaththaanam eeka hariyata karapanko bQQ',
      expected: 'අඩෝ වැඩක් බාරගත්තානම් ඒක හරියට කරපන්කො බං'
    },
    {
      tcId: 'Neg_Fun_0003',
      name: 'Convert informal slang greeting',
      input: 'ela machan! supiri!!',
      expected: 'එල මචන්! සුපිරි!!'
    },
    {
      tcId: 'Neg_Fun_0004',
      name: 'Convert colloquial phrase',
      input: 'appatasiri, mata beheth bonna amathaka vunaa kiyahankoo',
      expected: 'අප්පටසිරි, මට බෙහෙත් බොන්න අමතක වුනා කියහන්කෝ'
    },
    {
      tcId: 'Neg_Fun_0005',
      name: 'Convert slang comparison phrase',
      input: 'eka poddak amaaruyi vagee',
      expected: 'එක පොඩ්ඩක් අමාරුයි වගේ'
    },
    {
      tcId: 'Neg_Fun_0006',
      name: 'Convert informal daily question',
      input: 'dhaen ithin monavadha karanne?',
      expected: 'දැන් ඉතින් මොනවද කරන්නේ?'
    },
    {
      tcId: 'Neg_Fun_0007',
      name: 'Convert phrase with varied capitalization',
      input: 'siraavata, ELA kiri machan',
      expected: 'සිරාවට, එළ කිරි මචන්'
    },
    {
      tcId: 'Neg_Fun_0008',
      name: 'Convert input with line breaks',
      input: 'mama gedhara yanavaa. oyaa enavadha maath ekka yanna?',
      expected: 'මම ගෙදර යනවා. ඔයා එනවාද මාත් එක්ක යන්න?'
    },
    {
      tcId: 'Neg_Fun_0009',
      name: 'Convert input with excessive punctuation',
      input: 'oyaa ennee!!!???',
      expected: 'ඔයා එන්නේ!!!???'
    },
    {
      tcId: 'Neg_Fun_0010',
      name: 'Convert mixed language with typos',
      input: 'Lamayi school yannee van ekee traffic nisaa late vennee office yanna',
      expected: 'ළමයි school යන්නේ van එකේ traffic නිසා late වෙන්නේ office යන්න'
    }
  ],
 
};

// Helper: write results back to an xlsx file
function writeResults(results) {
  const outPath = path.join(process.cwd(), 'working_sheet_results.xlsx');
  const ws = xlsx.utils.json_to_sheet(results);
  const wb = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(wb, ws, 'Results');
  xlsx.writeFile(wb, outPath);
}

// Page helper class
class TranslatorPage {
  constructor(page) {
    this.page = page;
  }

  async navigateToSite() {
    await this.page.goto(CONFIG.url);
    await this.page.waitForLoadState('networkidle');
    await this.page.waitForTimeout(CONFIG.timeouts.pageLoad);
  }

  getInputField() {
    return this.page.getByRole('textbox', { name: CONFIG.selectors.inputField });
  }

  getOutputLocator() {
    return this.page.locator(CONFIG.selectors.outputContainer).filter({ hasNot: this.page.locator('textarea') }).first();
  }

  async clearAndWait() {
    const input = this.getInputField();
    await input.fill('');
    await this.page.waitForTimeout(CONFIG.timeouts.afterClear);
  }

  async typeInput(text) {
    const input = this.getInputField();
    await input.fill(text);
  }

  async waitForOutput() {
    const output = this.getOutputLocator();
    await this.page.waitForSelector(CONFIG.selectors.outputContainer, { timeout: 10000 });
    await expect(output).not.toHaveText('', { timeout: 10000 });
    await this.page.waitForTimeout(CONFIG.timeouts.translation);
  }

  async getOutputText() {
    const output = this.getOutputLocator();
    const txt = (await output.textContent()) || '';
    return txt.trim();
  }

  async performTranslation(inputText) {
    await this.clearAndWait();
    await this.typeInput(inputText);
    await this.waitForOutput();
    return await this.getOutputText();
  }
}

// Results collector
const results = [];

test.describe('SwiftTranslator - Hard-coded Complete Test Suite', () => {
  // Positive functional tests
  for (const t of TEST_DATA.positive) {
    test(`${t.tcId} - ${t.name}`, async ({ page }) => {
      const translator = new TranslatorPage(page);
      await translator.navigateToSite();
      const actual = await translator.performTranslation(t.input);
      const pass = actual === t.expected;
      results.push({ TestID: t.tcId, Description: t.name, Input: t.input, ExpectedOutput: t.expected, ActualOutput: actual, Status: pass ? 'Pass' : 'Fail' });
      expect(actual).toBe(t.expected);
      await page.waitForTimeout(CONFIG.timeouts.betweenTests);
    });
  }

  // Negative functional tests
  for (const t of TEST_DATA.negative) {
    test(`${t.tcId} - ${t.name}`, async ({ page }) => {
      const translator = new TranslatorPage(page);
      await translator.navigateToSite();
      const actual = await translator.performTranslation(t.input);
      const pass = actual === t.expected;
      results.push({ TestID: t.tcId, Description: t.name, Input: t.input, ExpectedOutput: t.expected, ActualOutput: actual, Status: pass ? 'Pass' : 'Fail' });
      expect(actual).toBe(t.expected);
      await page.waitForTimeout(CONFIG.timeouts.betweenTests);
    });
  }

  test.afterAll(() => {
    try {
      writeResults(results);
      console.log('Results written to working_sheet_results.xlsx');
    } catch (e) {
      console.error('Failed to write results:', e);
    }
  });
});
