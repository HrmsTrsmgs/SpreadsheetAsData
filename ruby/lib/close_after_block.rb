# ブロック付きで開いたリソースだけを、ブロックの終了時に閉じます。
module CloseAfterBlock
  private

  def close_after_block(resource)
    return resource unless block_given?

    begin
      yield resource
    ensure
      resource.close
    end
  end
end
