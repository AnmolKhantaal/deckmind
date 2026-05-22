import sys
import os

EXAMPLES = [
    "Create a 5-slide pitch deck for a startup that uses AI to reduce food waste in restaurants",
    "Build a quarterly business review deck showing 40% revenue growth with key metrics and next steps",
    "Make a comparison deck contrasting remote work vs in-office work for a tech company",
]

OUTPUT_FILE = "deck.pptx"


def main():
    print("\n=== DeckMind MVP ===")
    print("Generating AI-powered presentations\n")

    print("Example prompts:")
    for i, ex in enumerate(EXAMPLES, 1):
        print(f"  {i}. {ex}")

    print()
    choice = input("Pick 1-3 or type your own prompt: ").strip()

    if choice in ("1", "2", "3"):
        prompt = EXAMPLES[int(choice) - 1]
        print(f"\nUsing: {prompt}")
    elif choice:
        prompt = choice
    else:
        print("No input provided. Exiting.")
        sys.exit(1)

    print("\n[1/3] Calling Claude to generate slide content...")
    try:
        from ai_service import generate_slides
        slides = generate_slides(prompt)
    except Exception as e:
        print(f"ERROR generating slides: {e}")
        sys.exit(1)

    print(f"      Generated {len(slides)} slides")
    for s in slides:
        print(f"        - [{s.get('type', '?')}] {s.get('title', '')[:60]}")

    print("\n[2/3] Rendering PPTX...")
    try:
        from prism import render
        pptx_bytes = render(slides)
    except Exception as e:
        print(f"ERROR rendering PPTX: {e}")
        sys.exit(1)

    print(f"      Rendered {len(pptx_bytes):,} bytes")

    print(f"\n[3/3] Saving to {OUTPUT_FILE}...")
    try:
        with open(OUTPUT_FILE, "wb") as f:
            f.write(pptx_bytes)
    except Exception as e:
        print(f"ERROR saving file: {e}")
        sys.exit(1)

    abs_path = os.path.abspath(OUTPUT_FILE)
    print(f"\nDone! Presentation saved to:\n  {abs_path}")
    print("\nOpen deck.pptx in PowerPoint or Google Slides to view your presentation.")


if __name__ == "__main__":
    main()
