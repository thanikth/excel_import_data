import { handleArticleMetadata } from '../server/article-metadata.mjs'

export default async function articleMetadata(req, res) {
  await handleArticleMetadata(req, res)
}
