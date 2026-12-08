# Is my degree already outdated?

Is what I'm studying still what companies want? So I went through the study plans of 36 universities and 965 job ads in 10 Middle Eastern countries, and made a Power BI dashboard to see what I'd find.

![Overview](4%20Dashboard/Screenshots/1%20Overview.png)

## What's in it

- 36 universities in 10 Middle Eastern countries
- 965 job ads, 781 of them for entry level or junior roles
- An AI score for each skill, based on public research data

The dashboard has four pages: Overview, Countries, AI exposure and About.

## What I found

- No country fully keeps up. Lebanon, Tunisia and the UAE are close. Egypt, Jordan, Qatar, Saudi Arabia and Turkey are partly outdated. Oman leans outdated, and Iraq didn't have enough ads to say.
- Cloud (AWS, Azure) is the main thing you'd have to learn on your own. At least 20% of the entry level ads ask for it in 6 of the 9 countries that got a result.

![Countries](4%20Dashboard/Screenshots/2%20Countries.png)
![AI exposure](4%20Dashboard/Screenshots/3%20AI%20exposure.png)

## How I did it

I got the current study plan for each degree, and the older plan from before ChatGPT (late 2022) when I could find it. I tagged every course with a skill area. An area counts as required if it's in a required course.

Then I collected entry level and junior ads for each country and used Python to find the skills each ad asks for. If at least 25% of a country's ads ask for an area, I count it as wanted.

For AI exposure, I matched each skill to work tasks in O*NET and scored how much of that work AI already does, using public data from Anthropic, OpenAI, Microsoft and the ILO.

Each country then goes through three tests, and each one gives 0 to 2 points. The first checks if most universities require what employers want. The second checks if the plans changed since ChatGPT. The third checks if AI is taught and if the degrees build skills AI is less likely to replace. 6 points is keeping up, 5 is nearly keeping up, 3 to 4 is partly outdated, and 0 to 2 is outdated.

A country needs at least 30 entry level ads to get a result. With 20 to 29 it only gets a lean, that's why Oman shows as leaning outdated. I ran every result 18 different ways with different cut-offs to see which ones hold up. I added the points system after I saw the first results, because the first rule put every country with enough ads in the same group.

## Folders

| Folder | What's inside |
|---|---|
| `1 University Plans` | Course lists from the 36 universities |
| `2 Job Ads` | The job ads workbook and the code |
| `3 AI Exposure` | The AI exposure workbook, the code and the public data I used |
| `4 Dashboard` | The Power BI project, its data, the theme and screenshots |

## How to open it

1. Install Power BI Desktop (it's free).
2. Open `4 Dashboard/Is My Degree Outdated.pbip`.
3. If the data doesn't load, go to Transform data, Edit parameters, and set `DataFolder` to where the `Dashboard Data` folder is on your computer.

## Notes on the data

- The job ads workbook here is a public version. The full ad texts belong to the companies that posted them, so I didn't include them.
- I didn't include the two Microsoft datasets because I couldn't find a licence that lets me share them.
- All the sources, their licences and where to get the Microsoft data are in `3 AI Exposure/Raw Data/Sources.md`.

## Author

Qusai Altaher
