# presenie examples

## One slide per record, with a table and a repeated group

Template slide (typed in PowerPoint):

```
[text box]  {context=$.pets[*]}
[title]     Pet - {{ @.name }}
[table]     | {context=@.food[*]}Liked food |
            | {{ @ }}                       |
[group]     [arrow shape: {{ @ }}] [text box: {context=@.food[*] dir=90 gap=4pt}]
[footer]    {{ $.meta }} – generated {{ $.date }}
[notes]     Talk about {{ @.name }} the {{ @.type }}.
```

Data (`pets.yaml`):

```yaml
meta: Pet store
date: 2026-12-01
pets:
  - name: Harry
    type: dog
    food: [sausages, kibble]
  - name: Big Bird
    type: bird
    food: [seed, corn, cuttlefish]
```

```bash
presenie merge -t pets.pptx -d pets.yaml -o out.pptx --strict
```

The result has two pet slides. Each has a table with one row per food and one arrow per food,
stacked downwards 4pt apart.

## Images

Set a picture's alt text to `{{ @.photo }}`:

```json
{ "people": [ { "name": "Ana", "photo": "photos/ana.jpg" },
              { "name": "Bo",  "photo": "https://example.com/bo.png" },
              { "name": "Cy",  "photo": "data:image/png;base64,iVBORw0..." } ] }
```

Paths are relative to the data file. Add `--offline` to refuse URLs. Identical images are
stored once.

## Piping data in from another tool

```bash
curl -s https://api.example.com/report | presenie merge -t report.pptx -d - -f json -o report.pptx --report json
```

## Reading the inspect output

```bash
presenie inspect deck.pptx --json | jq '.slides[] | {number, repeat, fields: [.shapes[].placeholders[]?]}'
```
