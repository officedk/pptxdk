import { DeepSeekSystemsDeck } from "@pptxdk/deepseek-systems";
import { createElement } from "react";

// The activity page also expands when the CLI paints only the architecture pages.
export default function ReadmeDeck() {
  return createElement(DeepSeekSystemsDeck, {
    fetchProject: async (input) => {
      const url = new URL(input instanceof Request ? input.url : input);
      const name = url.pathname.split("/").at(-1);
      return Response.json({
        name,
        html_url: `https://github.com/deepseek-ai/${name}`,
        stargazers_count: 0,
      });
    },
  });
}
