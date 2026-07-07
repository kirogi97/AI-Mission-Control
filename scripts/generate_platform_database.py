from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.formatting.rule import CellIsRule
from workbook_theme import apply_brand_theme, add_sheet_nav, add_quick_actions, style_header_row, protect_sheet

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Platform-Database.xlsx'

COMPANIES = [
    {
        'Company': 'OpenAI', 'Official Website': 'https://openai.com', 'Application Link': 'https://openai.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS, Go', 'Hourly Pay': 70, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.8, 'Pros': 'Top-tier AI work, strong brand', 'Cons': 'Very competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for advanced AI engineering opportunities', 'Score': 0
    },
    {
        'Company': 'Anthropic', 'Official Website': 'https://www.anthropic.com', 'Application Link': 'https://www.anthropic.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 68, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.7, 'Pros': 'Strong research culture', 'Cons': 'Selective process', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great fit for ML and prompt engineering', 'Score': 0
    },
    {
        'Company': 'Scale AI', 'Official Website': 'https://scale.com', 'Application Link': 'https://scale.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, SQL', 'Hourly Pay': 45, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Wide AI task variety', 'Cons': 'Can be repetitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong for data and evaluation work', 'Score': 0
    },
    {
        'Company': 'DataAnnotation', 'Official Website': 'https://www.dataannotation.tech', 'Application Link': 'https://www.dataannotation.tech/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, English', 'Hourly Pay': 35, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 4.2, 'Pros': 'Fast onboarding', 'Cons': 'Lower pay', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good starter platform for model evaluation', 'Score': 0
    },
    {
        'Company': 'Outlier', 'Official Website': 'https://outlier.ai', 'Application Link': 'https://outlier.ai/for-experts', 'Country': 'Canada', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JavaScript', 'Hourly Pay': 50, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.4, 'Pros': 'Stable projects', 'Cons': 'Variable demand', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for coding and writing evaluations', 'Score': 0
    },
    {
        'Company': 'Appen', 'Official Website': 'https://appen.com', 'Application Link': 'https://appen.com/careers', 'Country': 'Australia', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'English', 'Hourly Pay': 28, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 4.0, 'Pros': 'Large volume of work', 'Cons': 'Lower rates', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for support-related AI tasks', 'Score': 0
    },
    {
        'Company': 'Remotasks', 'Official Website': 'https://remotasks.com', 'Application Link': 'https://remotasks.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'English', 'Hourly Pay': 22, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 3.7, 'Pros': 'Easy entry', 'Cons': 'Limited upward growth', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Best for quick starter tasks', 'Score': 0
    },
    {
        'Company': 'TELUS International AI', 'Official Website': 'https://www.telusinternational.com', 'Application Link': 'https://www.telusinternational.com/careers', 'Country': 'Canada', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'English, French', 'Hourly Pay': 30, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.1, 'Pros': 'Reliable workflows', 'Cons': 'Can be inconsistent', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for multilingual data tasks', 'Score': 0
    },
    {
        'Company': 'OneForma', 'Official Website': 'https://oneforma.com', 'Application Link': 'https://oneforma.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'English', 'Hourly Pay': 26, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 4.0, 'Pros': 'Frequent microtasks', 'Cons': 'Low pay', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for building volume', 'Score': 0
    },
    {
        'Company': 'Labelbox', 'Official Website': 'https://labelbox.com', 'Application Link': 'https://labelbox.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, SQL', 'Hourly Pay': 42, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.2, 'Pros': 'Strong data labeling ecosystem', 'Cons': 'Not always AI-focused', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for annotation and data quality roles', 'Score': 0
    },
    {
        'Company': 'AIFunnels', 'Official Website': 'https://aifunnels.com', 'Application Link': 'https://aifunnels.com/jobs', 'Country': 'UK', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 38, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.1, 'Pros': 'AI workflow projects', 'Cons': 'Smaller company', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for AI product ops roles', 'Score': 0
    },
    {
        'Company': 'Toptal', 'Official Website': 'https://www.toptal.com', 'Application Link': 'https://www.toptal.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, React', 'Hourly Pay': 80, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.9, 'Pros': 'Excellent pay', 'Cons': 'A very high bar', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Best for senior-level developers', 'Score': 0
    },
    {
        'Company': 'Turing', 'Official Website': 'https://turing.com', 'Application Link': 'https://turing.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, React', 'Hourly Pay': 75, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.7, 'Pros': 'Strong remote engineering opportunities', 'Cons': 'Intense vetting', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great fit for software developers', 'Score': 0
    },
    {
        'Company': 'Andela', 'Official Website': 'https://andela.com', 'Application Link': 'https://andela.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, React', 'Hourly Pay': 60, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Strong developer network', 'Cons': 'Role availability varies', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for product and engineering teams', 'Score': 0
    },
    {
        'Company': 'Hugging Face', 'Official Website': 'https://huggingface.co', 'Application Link': 'https://huggingface.co/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 65, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'Medium', 'Community Rating': 4.8, 'Pros': 'Great AI community', 'Cons': 'Small team dynamics', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for developer-first AI work', 'Score': 0
    },
    {
        'Company': 'Cohere', 'Official Website': 'https://cohere.com', 'Application Link': 'https://cohere.com/careers', 'Country': 'Canada', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 72, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.6, 'Pros': 'Strong LLM work', 'Cons': 'Competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good for prompt and model evaluation pipelines', 'Score': 0
    },
    {
        'Company': 'Mistral AI', 'Official Website': 'https://mistral.ai', 'Application Link': 'https://mistral.ai/careers', 'Country': 'France', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, C++', 'Hourly Pay': 70, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.5, 'Pros': 'Excellent frontier AI brand', 'Cons': 'Hard to break in', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for advanced AI engineering', 'Score': 0
    },
    {
        'Company': 'Adept AI', 'Official Website': 'https://www.adept.ai', 'Application Link': 'https://www.adept.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 66, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.4, 'Pros': 'Excellent AI product work', 'Cons': 'Selective hiring', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for agents and automation', 'Score': 0
    },
    {
        'Company': 'Luma AI', 'Official Website': 'https://lumalabs.ai', 'Application Link': 'https://lumalabs.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, JS', 'Hourly Pay': 58, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Creative AI products', 'Cons': 'Some roles are niche', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for product and platform roles', 'Score': 0
    },
    {
        'Company': 'Midjourney', 'Official Website': 'https://midjourney.com', 'Application Link': 'https://www.midjourney.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Design, English', 'Hourly Pay': 55, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.6, 'Pros': 'Strong creative AI brand', 'Cons': 'Less coding-oriented', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Best for creative operations and prompts', 'Score': 0
    },
    {
        'Company': 'Synthesia', 'Official Website': 'https://www.synthesia.io', 'Application Link': 'https://www.synthesia.io/careers', 'Country': 'UK', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 54, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.4, 'Pros': 'Fast-growing platform', 'Cons': 'Roles may be limited', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for product and automation roles', 'Score': 0
    },
    {
        'Company': 'Runway', 'Official Website': 'https://runwayml.com', 'Application Link': 'https://runwayml.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 56, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Strong AI media products', 'Cons': 'Competitive niche', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for developers in media AI', 'Score': 0
    },
    {
        'Company': 'Poe', 'Official Website': 'https://poe.com', 'Application Link': 'https://poe.com/creator', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'English', 'Hourly Pay': 32, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 4.1, 'Pros': 'Low barrier entry', 'Cons': 'Smaller payouts', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for prompt and content work', 'Score': 0
    },
    {
        'Company': 'Krea AI', 'Official Website': 'https://www.krea.ai', 'Application Link': 'https://www.krea.ai/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'No', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'English', 'Hourly Pay': 34, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 4.0, 'Pros': 'Friendly creative workflows', 'Cons': 'Not many technical roles', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for creative AI review work', 'Score': 0
    },
    {
        'Company': 'DeepL', 'Official Website': 'https://www.deepl.com', 'Application Link': 'https://www.deepl.com/en/jobs', 'Country': 'Germany', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 48, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Excellent NLP brand', 'Cons': 'Competitive', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good fit for language and AI tooling roles', 'Score': 0
    },
    {
        'Company': 'Abridge', 'Official Website': 'https://www.abridge.com', 'Application Link': 'https://www.abridge.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 62, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.6, 'Pros': 'Strong healthcare AI angle', 'Cons': 'Harder entry', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent fit for healthcare and AI engineering', 'Score': 0
    },
    {
        'Company': 'Suki AI', 'Official Website': 'https://www.suki.ai', 'Application Link': 'https://www.suki.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 60, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.4, 'Pros': 'Healthcare and voice AI', 'Cons': 'Specialized', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for healthcare and support workflows', 'Score': 0
    },
    {
        'Company': 'Nabla', 'Official Website': 'https://www.nabla.com', 'Application Link': 'https://www.nabla.com/careers', 'Country': 'France', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 58, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Healthcare AI product', 'Cons': 'Smaller team', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong healthcare AI fit', 'Score': 0
    },
    {
        'Company': 'Ada Health', 'Official Website': 'https://ada.com', 'Application Link': 'https://ada.com/careers', 'Country': 'Germany', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'Yes', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 57, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Excellent healthcare AI', 'Cons': 'Selective roles', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great target for healthcare AI transitions', 'Score': 0
    },
    {
        'Company': 'Cognigy', 'Official Website': 'https://www.cognigy.com', 'Application Link': 'https://www.cognigy.com/careers', 'Country': 'Germany', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 48, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.2, 'Pros': 'Customer support AI', 'Cons': 'Less research-heavy', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for support and automation', 'Score': 0
    },
    {
        'Company': 'Intercom', 'Official Website': 'https://www.intercom.com', 'Application Link': 'https://www.intercom.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Ruby, JS', 'Hourly Pay': 64, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.7, 'Pros': 'Great customer experience AI', 'Cons': 'Product-focused', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong for AI support product work', 'Score': 0
    },
    {
        'Company': 'LivePerson', 'Official Website': 'https://www.liveperson.com', 'Application Link': 'https://www.liveperson.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 50, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.1, 'Pros': 'Strong conversational AI', 'Cons': 'Some legacy systems', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good support automation fit', 'Score': 0
    },
    {
        'Company': 'Gupshup', 'Official Website': 'https://www.gupshup.io', 'Application Link': 'https://www.gupshup.io/careers', 'Country': 'India', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 42, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Low', 'Community Rating': 4.1, 'Pros': 'Messaging AI focus', 'Cons': 'Smaller company footprint', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for messaging and support automation', 'Score': 0
    },
    {
        'Company': 'Braintrust', 'Official Website': 'https://braintrust.com', 'Application Link': 'https://braintrust.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, TS', 'Hourly Pay': 70, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.8, 'Pros': 'Excellent remote freelance network', 'Cons': 'Competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good for remote developer gigs', 'Score': 0
    },
    {
        'Company': 'Upwork', 'Official Website': 'https://www.upwork.com', 'Application Link': 'https://www.upwork.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 45, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Low', 'Community Rating': 4.2, 'Pros': 'Huge marketplace', 'Cons': 'Client volatility', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good for flexible AI engineering work', 'Score': 0
    },
    {
        'Company': 'Freelancer', 'Official Website': 'https://www.freelancer.com', 'Application Link': 'https://www.freelancer.com/jobs', 'Country': 'Australia', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 40, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Low', 'Application Difficulty': 'Low', 'Community Rating': 3.9, 'Pros': 'Easy to start', 'Cons': 'Competitive bidding', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for getting initial momentum', 'Score': 0
    },
    {
        'Company': 'Codementor', 'Official Website': 'https://www.codementor.io', 'Application Link': 'https://www.codementor.io/mentors', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, React', 'Hourly Pay': 55, 'Payment Method': 'PayPal', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Strong developer mentorship', 'Cons': 'Not always AI-specific', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Great for engineering-focused consultations', 'Score': 0
    },
    {
        'Company': 'GorillaLogic', 'Official Website': 'https://gorillalogic.com', 'Application Link': 'https://gorillalogic.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, Java', 'Hourly Pay': 52, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.2, 'Pros': 'Strong engineering pipelines', 'Cons': 'Not AI-native', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for engineering-to-AI transition', 'Score': 0
    },
    {
        'Company': 'Aisera', 'Official Website': 'https://www.aisera.com', 'Application Link': 'https://www.aisera.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 54, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.2, 'Pros': 'Support automation platform', 'Cons': 'Less consumer-facing', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Great for support and enterprise AI work', 'Score': 0
    },
    {
        'Company': 'NVIDIA', 'Official Website': 'https://www.nvidia.com', 'Application Link': 'https://www.nvidia.com/en-us/about-nvidia/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, C++', 'Hourly Pay': 78, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.8, 'Pros': 'Excellent AI infrastructure', 'Cons': 'Very selective', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Top-tier for AI systems engineers', 'Score': 0
    },
    {
        'Company': 'Databricks', 'Official Website': 'https://www.databricks.com', 'Application Link': 'https://www.databricks.com/company/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, Scala', 'Hourly Pay': 76, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.7, 'Pros': 'Strong data and AI platform', 'Cons': 'Hard to enter', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for Python-heavy data AI roles', 'Score': 0
    },
    {
        'Company': 'H2O.ai', 'Official Website': 'https://h2o.ai', 'Application Link': 'https://h2o.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, R', 'Hourly Pay': 60, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Great ML tooling', 'Cons': 'Smaller market', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good fit for ML engineers', 'Score': 0
    },
    {
        'Company': 'Vercel', 'Official Website': 'https://vercel.com', 'Application Link': 'https://vercel.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, React', 'Hourly Pay': 74, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.8, 'Pros': 'Excellent developer platform', 'Cons': 'Very selective', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Perfect for React and developer tools', 'Score': 0
    },
    {
        'Company': 'Supabase', 'Official Website': 'https://supabase.com', 'Application Link': 'https://supabase.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, SQL', 'Hourly Pay': 68, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.6, 'Pros': 'Strong developer community', 'Cons': 'Not AI-native', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Useful for developer platform transition', 'Score': 0
    },
    {
        'Company': 'Retool', 'Official Website': 'https://retool.com', 'Application Link': 'https://retool.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, React', 'Hourly Pay': 66, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.4, 'Pros': 'Great product engineering', 'Cons': 'Not AI-native', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for developer-led AI products', 'Score': 0
    },
    {
        'Company': 'Modal', 'Official Website': 'https://modal.com', 'Application Link': 'https://modal.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, AWS', 'Hourly Pay': 72, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Great Python engineering', 'Cons': 'Still growing', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for Python and AI infra', 'Score': 0
    },
    {
        'Company': 'Cognition AI', 'Official Website': 'https://cognition.ai', 'Application Link': 'https://cognition.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, React', 'Hourly Pay': 71, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.6, 'Pros': 'Very strong AI lab feel', 'Cons': 'High selectivity', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for AI product engineering', 'Score': 0
    },
    {
        'Company': 'Adept', 'Official Website': 'https://www.adept.ai', 'Application Link': 'https://www.adept.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 69, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.4, 'Pros': 'Agentic AI work', 'Cons': 'High bar', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for AI automation', 'Score': 0
    },
    {
        'Company': 'Pinecone', 'Official Website': 'https://www.pinecone.io', 'Application Link': 'https://www.pinecone.io/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, Go', 'Hourly Pay': 67, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Strong vector database AI', 'Cons': 'Smaller company', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for LLM infrastructure', 'Score': 0
    },
    {
        'Company': 'Weights & Biases', 'Official Website': 'https://wandb.ai', 'Application Link': 'https://wandb.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, Go', 'Hourly Pay': 70, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.6, 'Pros': 'Excellent ML tooling', 'Cons': 'Competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for Python and ML work', 'Score': 0
    },
    {
        'Company': 'LlamaIndex', 'Official Website': 'https://www.llamaindex.ai', 'Application Link': 'https://www.llamaindex.ai/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 62, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Great agent/tooling ecosystem', 'Cons': 'Smaller company', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great fit for LLM application developers', 'Score': 0
    },
    {
        'Company': 'LangChain', 'Official Website': 'https://www.langchain.com', 'Application Link': 'https://www.langchain.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, TypeScript', 'Hourly Pay': 64, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Excellent AI app framework', 'Cons': 'Start-up pace', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for Python and AI app builders', 'Score': 0
    },
    {
        'Company': 'Unstructured', 'Official Website': 'https://unstructured.io', 'Application Link': 'https://unstructured.io/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, Rust', 'Hourly Pay': 61, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.3, 'Pros': 'Great data pipeline work', 'Cons': 'Niche', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Excellent for data/LLM integration work', 'Score': 0
    },
    {
        'Company': 'Clarifai', 'Official Website': 'https://www.clarifai.com', 'Application Link': 'https://www.clarifai.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'Python, JS', 'Hourly Pay': 55, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.2, 'Pros': 'Strong computer vision AI', 'Cons': 'Not always open roles', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good for vision and AI integration', 'Score': 0
    },
    {
        'Company': 'GitHub Copilot', 'Official Website': 'https://github.com/features/copilot', 'Application Link': 'https://github.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, Python', 'Hourly Pay': 73, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.8, 'Pros': 'Excellent developer product', 'Cons': 'Very competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Perfect for developer-led AI roles', 'Score': 0
    },
    {
        'Company': 'Replit', 'Official Website': 'https://replit.com', 'Application Link': 'https://replit.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, Python', 'Hourly Pay': 66, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Excellent dev experience', 'Cons': 'Still scaling', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Strong fit for software engineers moving into AI', 'Score': 0
    },
    {
        'Company': 'Notion AI', 'Official Website': 'https://www.notion.so', 'Application Link': 'https://www.notion.so/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'TypeScript, React', 'Hourly Pay': 70, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.6, 'Pros': 'Excellent product AI', 'Cons': 'High competition', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for AI product and frontend engineering', 'Score': 0
    },
    {
        'Company': 'Linear', 'Official Website': 'https://linear.app', 'Application Link': 'https://linear.app/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'No', 'Languages': 'TypeScript, React', 'Hourly Pay': 72, 'Payment Method': 'Wise', 'Assessment Difficulty': 'High', 'Application Difficulty': 'High', 'Community Rating': 4.7, 'Pros': 'Excellent developer experience', 'Cons': 'Selective', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for modern product engineering', 'Score': 0
    },
    {
        'Company': 'Zapier', 'Official Website': 'https://zapier.com', 'Application Link': 'https://zapier.com/jobs', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'Python, JS', 'Hourly Pay': 65, 'Payment Method': 'Bank Transfer', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.5, 'Pros': 'Automation AI workflows', 'Cons': 'Not always AI-native', 'Status': 'Active', 'Priority': 'Medium', 'Last Updated': '2026-07-07', 'Notes': 'Good fit for automation and integrations', 'Score': 0
    },
    {
        'Company': 'Miro', 'Official Website': 'https://miro.com', 'Application Link': 'https://miro.com/careers', 'Country': 'USA', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'TypeScript, React', 'Hourly Pay': 67, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.4, 'Pros': 'Excellent collaboration AI', 'Cons': 'High demand', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Good for AI product and collaboration experiences', 'Score': 0
    },
    {
        'Company': 'Canva', 'Official Website': 'https://www.canva.com', 'Application Link': 'https://www.canva.com/careers', 'Country': 'Australia', 'Remote': 'Yes', 'Accepts Kenya': 'Yes', 'Coding Tasks': 'Yes', 'Medical Tasks': 'No', 'Writing Tasks': 'Yes', 'Languages': 'TypeScript, React', 'Hourly Pay': 69, 'Payment Method': 'Wise', 'Assessment Difficulty': 'Medium', 'Application Difficulty': 'Medium', 'Community Rating': 4.6, 'Pros': 'Great product AI work', 'Cons': 'Competitive', 'Status': 'Active', 'Priority': 'High', 'Last Updated': '2026-07-07', 'Notes': 'Great for visual AI and product engineering', 'Score': 0
    },
]


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'AI Platform Database'
    apply_brand_theme(ws, 'AI Mission Control', 'AI platform database and opportunity radar', max_rows=120, max_cols=30, freeze='A2')

    headers = [
        'Company', 'Official Website', 'Application Link', 'Country', 'Remote', 'Accepts Kenya', 'Coding Tasks', 'Medical Tasks', 'Writing Tasks', 'Languages', 'Hourly Pay', 'Payment Method', 'Assessment Difficulty', 'Application Difficulty', 'Community Rating', 'Pros', 'Cons', 'Status', 'Priority', 'Last Updated', 'Notes', 'Score', 'Recommendation'
    ]
    ws.append(headers)

    for company in COMPANIES:
        ws.append([company[h] for h in headers[:-2]])

    style_header_row(ws, 'A1:W1')

    # scoring based on profile
    profile = {
        'software_developer': 1,
        'python': 1,
        'fastapi': 1,
        'react': 1,
        'linux': 1,
        'healthcare': 1,
        'customer_support': 1,
    }

    for row_idx in range(2, len(COMPANIES) + 2):
        company_name = ws.cell(row=row_idx, column=1).value
        row = ws[row_idx]
        score = 0
        # base fit by skills
        languages = str(ws.cell(row=row_idx, column=10).value).lower()
        if 'python' in languages:
            score += 18
        if 'react' in languages:
            score += 12
        if 'fastapi' in languages:
            score += 8
        if 'linux' in languages:
            score += 6
        if 'javascript' in languages or 'typescript' in languages:
            score += 7
        if ws.cell(row=row_idx, column=7).value == 'Yes':
            score += 10
        if ws.cell(row=row_idx, column=8).value == 'Yes':
            score += 8
        if ws.cell(row=row_idx, column=9).value == 'Yes':
            score += 6
        if ws.cell(row=row_idx, column=5).value == 'Yes':
            score += 5
        if ws.cell(row=row_idx, column=6).value == 'Yes':
            score += 5
        pay = ws.cell(row=row_idx, column=11).value or 0
        score += min(pay // 8, 12)
        rating = ws.cell(row=row_idx, column=15).value or 0
        score += int(rating * 3)
        difficulty = str(ws.cell(row=row_idx, column=13).value).lower()
        if difficulty == 'low':
            score += 4
        elif difficulty == 'medium':
            score += 2
        else:
            score -= 3
        # adjust for healthcare/customer support fit
        if ws.cell(row=row_idx, column=8).value == 'Yes':
            score += 4
        if ws.cell(row=row_idx, column=9).value == 'Yes':
            score += 3
        ws.cell(row=row_idx, column=22, value=score)
        if score >= 100:
            recommendation = 'Top 20'
        elif score >= 85:
            recommendation = 'High Priority'
        elif score >= 70:
            recommendation = 'Medium Priority'
        else:
            recommendation = 'Watchlist'
        ws.cell(row=row_idx, column=23, value=recommendation)

    # sort by score descending
    data_rows = list(ws.iter_rows(min_row=2, max_row=len(COMPANIES)+1, values_only=False))
    data_rows.sort(key=lambda r: (r[21].value or 0), reverse=True)

    # rewrite sorted rows
    for idx, row in enumerate(data_rows, start=2):
        for col_idx, cell in enumerate(row, start=1):
            ws.cell(row=idx, column=col_idx, value=cell.value)

    # format and conditional formatting
    for row in ws.iter_rows(min_row=1, max_row=len(COMPANIES)+1, min_col=1, max_col=23):
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            cell.font = Font(color='FFFFFF', size=9)
            cell.alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color='3F4468')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=1, max_row=len(COMPANIES)+1, min_col=1, max_col=23):
        for cell in row:
            cell.border = border

    for cell in ws[1]:
        cell.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
        cell.font = Font(color='FFFFFF', bold=True)

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 8
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 12
    ws.column_dimensions['H'].width = 12
    ws.column_dimensions['I'].width = 12
    ws.column_dimensions['J'].width = 18
    ws.column_dimensions['K'].width = 10
    ws.column_dimensions['L'].width = 14
    ws.column_dimensions['M'].width = 16
    ws.column_dimensions['N'].width = 16
    ws.column_dimensions['O'].width = 10
    ws.column_dimensions['P'].width = 22
    ws.column_dimensions['Q'].width = 22
    ws.column_dimensions['R'].width = 10
    ws.column_dimensions['S'].width = 10
    ws.column_dimensions['T'].width = 16
    ws.column_dimensions['U'].width = 18
    ws.column_dimensions['V'].width = 12
    ws.column_dimensions['W'].width = 12

    ws.conditional_formatting.add('V2:V100', CellIsRule(operator='greaterThanOrEqual', formula=['100'], fill=PatternFill(fill_type='solid', fgColor='22C55E')))
    ws.conditional_formatting.add('V2:V100', CellIsRule(operator='between', formula=['85', '99'], fill=PatternFill(fill_type='solid', fgColor='F59E0B')))
    ws.conditional_formatting.add('V2:V100', CellIsRule(operator='lessThan', formula=['85'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))

    ws['Y1'] = 'Top 20 Recommendations'
    ws['Y1'].font = Font(color='FFFFFF', bold=True)
    ws['Y2'] = '=FILTER(A2:A100, W2:W100="Top 20")'
    ws['Y2'].font = Font(color='C7D2FE')

    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
