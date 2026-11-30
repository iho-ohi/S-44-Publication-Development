#!/usr/bin/env ruby
# frozen_string_literal: true

# DOCX to Metanorma (IHO flavor) AsciiDoc converter for IHO S-44
# "IHO Standards for Hydrographic Surveys", built on uniword.
#
# Derived from metanorma/mn-samples-iho script/docx2mn.rb (the S-121
# converter) and adapted for the S-44 Ed. 6.3.0 document:
# - front matter is marked by the Word style "PreChapters" (PREFACE,
#   INTRODUCTION, DOCUMENT HISTORY, GLOSSARY) and is emitted as
#   [.preface] sections in 00-front-matter.adoc;
# - the photographic cover page (first body image before the first
#   chapter heading) is extracted to images/cover.<ext> and excluded
#   from the body flow - the metanorma-iho flavor renders its own
#   cover from bibliographic metadata;
# - document.adoc carries the S-44 6.3.0 attributes following the
#   conventions already used in this repository.
#
# Usage:
#   ruby script/docx2mn.rb reference-docs/<S-44>.docx sources/6.3.0
#
# Requires the uniword gem (1.7+) on the default gem path. The XML
# adapter is pinned before parsing because lutaml-model treats the
# unset adapter as a nil delegate that uniword's boot save/restore
# cannot round-trip (uniword with_boot_adapter + lutaml-model
# AdapterResolver#set_adapter_type would receive nil).

require "fileutils"
require "optparse"
require "uri"

# table_tennis is pinned first: plurimath's unitsdb chain requires
# ~> 0.0.7 while the lutaml/leptris stack activates 1.0.0 - activation
# order decides which wins. omml >= 0.2.12 accepts bare <m:oMath> roots
# (inline Word equations); 0.2.11 and older reject them.
gem "table_tennis", "~> 0.0.7"
gem "omml", ">= 0.2.12"
require "plurimath"

gem "uniword", ">= 1.7"
require "uniword"
require "lutaml/model"
require "zip"

Lutaml::Model::Config.xml_adapter_type =
  begin
    require "leptris"
    :leptris
  rescue LoadError
    require "nokogiri"
    :nokogiri
  end

module S44DocxToMn
  W = Uniword::Wordprocessingml

  class Converter
    Block = Struct.new(
      :type, :para, :paras, :table, :level, :style, :num_id, :ilvl, :fmt,
      :caption, :caption_kind, :anchor, :anchors, :images, :obligation,
      :is_appendix, :biblio, :front, keyword_init: true
    )

    Segment = Struct.new(:text, :raw, :bold, :italic, :sup, :sub,
                         keyword_init: true)

    PARAGRAPH_CHILDREN = {
      "r" => :runs, "hyperlink" => :hyperlinks,
      "bookmarkStart" => :bookmark_starts, "bookmarkEnd" => :bookmark_ends,
      "fldChar" => :field_chars, "instrText" => :instr_text,
      "fldSimple" => :simple_fields, "oMath" => :o_maths,
      "oMathPara" => :o_math_paras, "sdt" => :sdts,
    }.freeze

    RUN_CHILDREN = {
      "t" => :text, "br" => :break, "tab" => :tab, "drawing" => :drawings,
      "pict" => :pictures, "noBreakHyphen" => :no_break_hyphen, "sym" => :sym,
    }.freeze

    # Orphaned internal hyperlinks in the source docx: their bookmark
    # targets no longer exist in this revision of the document. Links
    # that still have a meaningful target are re-pointed below; dead
    # targets render as plain text.
    BOOKMARK_OVERRIDES = {
      # "The information contained in annexes B, C, and D provide some
      # guidance on quality control..." -> Annex B, Guidelines for
      # Quality Management
      "Quality_Control" => "annex-guidelines-quality-management",
    }.freeze

    GLOSSARY_TERM_TARGETS = {
      "feature" => /\AFeature:/,
      "Under_Keel_Clearance" => /\AUnderkeel Clearance:/i,
    }.freeze

    DROP_LINKS = %w[Note_1 Note_1_Bis Random_Error].freeze

    ANNEX_SEQUENCE = [
      { file: "ab-quality-management.adoc",
        anchor: "annex-guidelines-quality-management",
        title: "Guidelines for quality management" },
      { file: "ac-quality-control.adoc",
        anchor: "annex-guidance-priori",
        title: "Guidance for a priori and a posteriori quality control" },
      { file: "ad-gridded-bathymetry.adoc",
        anchor: "annex-gridded-bathymetry",
        title: "Gridded bathymetry considerations" },
    ].freeze

    ANNEX_A = { file: "aa-matrix-guidance.adoc", anchor: "annex-matrix-guidance",
                title: "Matrix guidance" }.freeze

    DOCUMENT_ATTRIBUTES = {
      title: "IHO Standards for Hydrographic Surveys",
      series: "S",
      docnumber: "44",
      doctype: "standard",
      edition: "6.3.0",
      language: "en",
      published_date: "2026-03",
      copyright_year: "2026",
      status: "in-force",
      committee: "hssc",
    }.freeze

    attr_reader :warnings

    def initialize(docx_path, out_dir)
      @docx_path = docx_path
      @out_dir = out_dir
      @doc = Uniword::DocumentFactory.from_file(docx_path)
      @zip = Zip::File.open(docx_path)
      @warnings = []
      @notes = []
      @used_ids = {}
      @anchor_for_bookmark = {}
      @blocks = []
      @rels = build_rels
      @numbering_cache = {}
      @images = []
      @cover = nil
      @fig_seq = 0
      @tbl_seq = 0
      @math_skipped = 0
      @pending_anchors = []
      @math_queue = build_math_queue
      @formula_count = 0
    end

    def run
      classify
      postprocess
      extract_cover
      assign_anchors
      write_output
    end

    private

    def warn_once(msg)
      @warnings << msg unless @warnings.include?(msg)
    end

    # Raw <m:oMath>/<m:oMathPara> fragments from word/document.xml, in
    # document order. The uniword object model cannot hand back the
    # original OMML XML (its serializer re-roots namespaces), and
    # plurimath needs correct namespace declarations to parse, so the
    # fragments are wrapped with the standard namespaces before parsing.
    def build_math_queue
      entry = @zip.find_entry("word/document.xml")
      return [] unless entry

      xml = entry.get_input_stream.read
      xml = xml.force_encoding("UTF-8")
      xml.scan(%r{<m:oMathPara>.*?</m:oMathPara>|<m:oMath>.*?</m:oMath>}m)
        .map do |frag|
          frag.sub(/\A<(m:oMathPara|m:oMath)([^>]*)>/) do
            %(<#{Regexp.last_match(1)} xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">)
          end
        end
    end

    # Convert the next queued OMML fragment to AsciiMath. Traversal order
    # (element_order) matches document order, so popping is aligned with
    # the paragraphs the converter renders.
    def next_formula_asciimath
      raw = @math_queue.shift
      return nil unless raw

      @formula_count += 1
      Plurimath::Math.parse(raw, :omml).to_asciimath.strip
    rescue StandardError => e
      warn_once("OMML formula #{(@formula_count || 1)} could not be converted (#{e.class}); transcribe manually")
      nil
    end

    def note_once(msg)
      @notes << msg unless @notes.include?(msg)
    end

    # ---------------------------------------------------------------- rels

    def build_rels
      Array(@doc.document_rels&.relationships).each_with_object({}) do |r, h|
        h[r.id] = { target: r.target.to_s, mode: r.target_mode.to_s }
      end
    end

    # ----------------------------------------------------------- numbering

    def numbering_levels(num_id)
      @numbering_cache[num_id] ||=
        begin
          d = @doc.numbering_configuration.get_definition_for_num_id(num_id)
          d ? d.levels.to_a : []
        end
    end

    def list_format(num_id, ilvl)
      numbering_levels(num_id)[ilvl.to_i]&.format_value || "decimal"
    end

    # ---------------------------------------------------- phase 1: classify

    def style_name(para)
      Array(para.properties&.style).first&.value.to_s
    end

    def numpr(para)
      np = para.properties&.numbering_properties
      return nil if np.nil? || np.num_id.nil?

      id = np.num_id.value.to_i
      return nil if id.zero?

      [id, np.ilvl&.value.to_i]
    end

    def paragraph_drawings(para)
      Array(para.runs).flat_map { |r| Array(r.drawings) }
    end

    BODY_CHILDREN = {
      "p" => :paragraphs, "tbl" => :tables, "sdt" => :structured_document_tags,
    }.freeze

    # Body#elements in uniword returns paragraphs before tables regardless of
    # document order; reconstruct the true order from element_order.
    def body_elements_in_order
      ordered = []
      each_named(@doc.body, BODY_CHILDREN) do |_name, item|
        ordered << item
      end
      ordered
    end

    def classify
      elements = expand_sdt(body_elements_in_order)
      elements.each_with_index do |el, idx|
        case el
        when W::Paragraph
          classify_paragraph(el, elements, idx)
        when W::Table
          @blocks << Block.new(type: :table, table: el)
        end
      end
    end

    def expand_sdt(elements)
      elements.flat_map do |el|
        if W::StructuredDocumentTag === el && el.content
          content = el.content
          expand_sdt(Array(content.paragraphs) + Array(content.tables))
        else
          [el]
        end
      end
    end

    def classify_paragraph(para, elements, idx)
      style = style_name(para)
      text = para.text.strip
      num = numpr(para)

      blk = Block.new(type: :body, para: para, style: style, anchors: [])

      if Array(para.o_maths).any? || Array(para.o_math_paras).any?
        # Display equations: the docx carries them as their own
        # otherwise-empty paragraph.
        blk.type = text.empty? ? :formula : :body
      end

      case style.downcase
      when "prechapters"
        blk.type = :front_heading
        blk.front = true
      when /\Aheading(\d)\z/
        blk.type = :heading
        blk.level = Regexp.last_match(1).to_i + 1
      when "figurecaption", "caption"
        if text.empty? && paragraph_drawings(para).any?
          blk.type = :body # image inside a caption-styled paragraph: figure
        else
          blk.type = :caption
          blk.caption_kind = text.match?(/\Afigure/i) ? :figure : :table
        end
      else
        blk.type = classify_body(para, text, num)
      end

      if blk.type == :list_item
        blk.num_id = num.first
        blk.ilvl = num.last
        blk.fmt = list_format(num.first, num.last)
      end
      @blocks << blk
    end

    def classify_body(para, text, num)
      if text.empty?
        # Paragraph#text excludes hyperlink innards - a hyperlink-only
        # paragraph (the GEBCO reference in Annex D) is real content
        return :body if paragraph_drawings(para).any?
        return :skip if toc_entry_paragraph?(para)
        return :body if Array(para.hyperlinks).any?
        return :skip if Array(para.bookmark_starts).empty?

        return :body # bookmark-only paragraph: inline anchor holder
      end
      return :skip if text.match?(/\Apage intentionally left blank\z/i)
      # Word TOC field whose cached entries are empty leaves only the
      # title paragraph; Metanorma generates its own table of contents.
      return :skip if text.match?(/\A(table of )?contents\z/i)
      # "Note:"-led paragraphs in S-44 6.3.0 carry no note style in the
      # source (the publication renders them as ordinary body text with a
      # bold lead) - they stay body paragraphs, never [NOTE] blocks.
      return :list_item if num

      :body
    end

    # ----------------------------------------------- phase 2: postprocess

    def postprocess
      mark_inline_captions
      convert_figures
      normalize_lists
      attach_captions
      scan_references
    end

    # Word lists frequently start at ilvl > 0; AsciiDoc lists must start at
    # the outermost marker, so offset each consecutive run by its min level.
    def normalize_lists
      run = []
      flush = lambda do
        min = run.map(&:ilvl).min
        run.each { |b| b.ilvl -= min } if min&.positive?
        run.clear
      end
      @blocks.each do |b|
        if b.type == :list_item
          run << b
        else
          flush.call
        end
      end
      flush.call
    end

    # Only bookmarks actually referenced somewhere get inline anchors;
    # structural anchors (headings/tables/figures) are always kept.
    def scan_references
      @referenced = {}
      walk_paragraphs(@blocks) do |p, _block|
        Array(p.hyperlinks).each { |h| @referenced[h.anchor] = true if h.anchor }
        Array(p.simple_fields).each do |f|
          m = f.instr.to_s.match(/\A\s*REF\s+(\S+)/i)
          @referenced[m[1]] = true if m
        end
        Array(p.instr_text).each do |it|
          m = it.content.to_s.match(/\A\s*REF\s+(\S+)/i)
          @referenced[m[1]] = true if m
        end
      end
    end

    def walk_paragraphs(blocks)
      blocks.each do |b|
        case b.type
        when :table
          table_paragraphs(b.table).each { |p| yield p, b }
        when :skip, :front_heading, :heading
          next
        else
          yield b.para, b if b.para
        end
      end
    end

    # Body paragraphs that are plainly captions ("Table 3-2 – ...",
    # "Figure A-1 - ...").
    def mark_inline_captions
      @blocks.each_with_index do |b, i|
        next unless b.type == :body && !b.anchors.any?

        txt = b.para.text.strip
        if txt.match?(/\Atable\s+[\dA-Za-z.\-]+\s*[-–—]/i) &&
           @blocks[i + 1]&.type == :table
          b.type = :caption
          b.caption_kind = :table
        elsif txt.match?(/\Afigure\s+[\dA-Za-z.\-]+\s*[-–—]/i)
          b.type = :caption
          b.caption_kind = :figure
        end
      end
    end

    # Standalone image paragraphs become figure blocks.
    def convert_figures
      @blocks.map! do |b|
        next b unless b.type == :body && b.para.text.strip.empty? &&
                      paragraph_drawings(b.para).any?

        b.type = :figure
        b.images = paragraph_drawings(b.para)
        b
      end
    end

    def attach_captions
      result = []
      pending = nil
      @blocks.each do |b|
        if b.type == :caption
          pending = b
          next
        end
        if pending
          result << pending unless attach_caption(pending, result, b)
          pending = nil
        end
        result << b
      end
      if pending
        result << pending unless attach_caption(pending, result, nil)
      end
      @blocks = result
    end

    def attach_caption(cap, result, next_block)
      if cap.caption_kind == :figure
        if next_block&.type == :figure
          next_block.caption = cap.para.text.strip
          return true
        end
        prev = result.reverse_each.find { |x| %i[figure body].include?(x.type) }
        if prev&.type == :figure
          prev.caption = cap.para.text.strip
          return true
        end
      elsif cap.caption_kind == :table && next_block&.type == :table
        next_block.caption = cap.para.text.strip
        return true
      end
      false
    end

    # Cover extraction: the first standalone image before the first
    # chapter/front heading is the photographic cover. It is written to
    # images/cover.<ext> and dropped from the flow; metanorma-iho renders
    # its own cover from the bibliographic metadata.
    def extract_cover
      first_head = @blocks.index do |b|
        %i[heading front_heading].include?(b.type)
      end
      return unless first_head

      fig_idx = @blocks.first(first_head).index { |b| b.type == :figure }
      return unless fig_idx

      blk = @blocks.delete_at(fig_idx)
      d = blk.images.first
      rid = d && picture_rid(d)
      return unless rid

      @cover = extract_image(rid, "cover")
      @notes << "cover page image extracted to images/#{@cover[:name]}#{@cover[:ext]}" if @cover
    end

    # -------------------------------------------------- phase 3: anchors

    def slugify(text)
      s = text.to_s.downcase.gsub(/[^a-z0-9]+/, "-").gsub(/\A-+|-+\z/, "")[0, 60]
      s.to_s.empty? ? "x" : s
    end

    def unique_id(base)
      id = base
      n = 1
      while @used_ids.key?(id)
        n += 1
        id = "#{base}-#{n}"
      end
      @used_ids[id] = true
      id
    end

    def assign_anchors
      @blocks.each do |b|
        case b.type
        when :heading, :front_heading
          title = b.para.text.strip
          prefix = b.type == :front_heading ? "front" : "sec"
          b.anchor = unique_id("#{prefix}-#{slugify(title)}")
        when :figure
          cap = caption_body(b.caption, "figure")
          @fig_seq += 1
          b.anchor = unique_id(cap.empty? ? "fig-#{@fig_seq}" : "fig-#{slugify(cap)}")
        when :table
          cap = caption_body(b.caption, "table")
          @tbl_seq += 1
          b.anchor = unique_id(cap.empty? ? "tbl-#{@tbl_seq}" : "tbl-#{slugify(cap)}")
        end
      end
      collect_bookmarks
    end

    def caption_body(caption, kind)
      body = caption.to_s
      stripped = body.sub(/\A#{kind}\s*[\dA-Za-z.\-–]*\s*[-–—:]\s*/i, "")
      return stripped.strip if stripped != body && !stripped.strip.empty?

      m = body.match(/\A#{kind}\s+[A-Za-z]?-?[\d.]+(?:\.\d+)*\s+(.*)\z/mi)
      return body.strip if m.nil? || m[1].empty?

      rest = m[1].strip
      rest.match?(/\A[A-Z0-9"“]/) ? rest : body.strip
    end

    def table_paragraphs(tbl)
      tbl.rows.flat_map { |r| r.cells.flat_map { |c| Array(c.paragraphs) } }
    end

    # Map every bookmark to an anchor: to a structural anchor when the
    # bookmark lives in a heading/table/figure, else to an inline anchor at
    # its paragraph position. Guarantees every internal reference resolves.
    def collect_bookmarks
      @blocks.each do |b|
        paras = case b.type
                when :heading, :front_heading then [b.para]
                when :table then table_paragraphs(b.table)
                when :figure then [b.para]
                else []
                end
        paras.each do |p|
          Array(p.bookmark_starts).each do |bm|
            name = bm.name.to_s
            target = b.anchor if %i[heading front_heading table figure].include?(b.type)
            @anchor_for_bookmark[name] ||= target if target
          end
        end
      end

      # Two bookmarks on the same paragraph are the same target: share
      # one id (AsciiDoc binds a single anchor per block; stacked [[id]]
      # lines silently drop all but the last).
      para_anchor = {}
      @blocks.each do |b|
        next unless %i[body bib note caption].include?(b.type)

        Array(b.para&.bookmark_starts).each do |bm|
          name = bm.name.to_s
          next if @anchor_for_bookmark.key?(name)
          next unless @referenced&.key?(name)

          key = b.para.object_id
          unless para_anchor.key?(key)
            para_anchor[key] = unique_id("bm-#{slugify(name)}")
            (b.anchors ||= []) << para_anchor[key]
          end
          @anchor_for_bookmark[name] = para_anchor[key]
        end
      end
      mint_glossary_term_anchors(para_anchor)
    end

    # Source hyperlinks whose targets were dropped from this revision of
    # the document are re-pointed at the glossary term they defined.
    def mint_glossary_term_anchors(para_anchor)
      GLOSSARY_TERM_TARGETS.each do |name, term_re|
        next if @anchor_for_bookmark.key?(name)

        blk = @blocks.find do |b|
          b.type == :body && b.para&.text&.match?(term_re)
        end
        next unless blk

        term_label = blk.para.text[/\A[^:]+/].to_s
        id = "glossary-#{slugify(term_label)}"
        unless para_anchor.key?(blk.para.object_id)
          para_anchor[blk.para.object_id] = id
          (blk.anchors ||= []) << id
        end
        @anchor_for_bookmark[name] = para_anchor[blk.para.object_id]
      end
    end

    # -------------------------------------------------- ordered traversal

    def each_named(model, mapping)
      counters = Hash.new(0)
      Array(model.element_order).each do |node|
        next unless node.respond_to?(:name) && node.name

        attr = mapping[node.name]
        next if attr.nil?

        collection = model.public_send(attr)
        if collection.is_a?(Array)
          item = collection[counters[node.name]]
          counters[node.name] += 1
        else
          item = collection
        end
        yield node.name, item if item
      end
    end

    # -------------------------------------------------- inline rendering

    def on_off(wrapper)
      return false if wrapper.nil?

      v = wrapper.respond_to?(:value) ? wrapper.value : wrapper
      v != false && v != "false" && v != "0" && v != "off" && !v.nil?
    end

    def render_inline(para, cell: false)
      segs = []
      field = nil
      each_named(para, PARAGRAPH_CHILDREN) do |name, item|
        case name
        when "r"
          if field && field[:phase] == :instr
            nil
          elsif field && field[:phase] == :display
            field[:display] << plain_run_text(item)
          else
            segs.concat(run_segments(item, cell: cell))
          end
        when "hyperlink"
          segs.concat(Array(hyperlink_segments(item, cell: cell)))
        when "fldChar"
          field = field_transition(field, item)
          if field && field[:done]
            segs << render_field(field[:instr], field[:display])
            field = nil
          end
        when "instrText"
          field[:instr] << item.content if field && field[:phase] == :instr
        when "fldSimple"
          segs << simple_field(item)
        when "oMath", "oMathPara", "sdt"
          if name == "sdt"
            @math_skipped += 1
          else
            # Inline math within a text paragraph.
            math = next_formula_asciimath
            segs << Segment.new(raw: "stem:[#{math}]") if math
          end
        end
      end
      join_segments(segs, cell: cell)
    end

    def field_transition(field, fld_char)
      type = fld_char.field_type.respond_to?(:value) ? fld_char.field_type&.value : fld_char.field_type
      case type
      when "begin" then { instr: +"", display: [], phase: :instr, done: false }
      when "separate" then field&.merge(phase: :display)
      when "end" then field&.merge(done: true)
      else field
      end
    end

    def render_field(instr, display)
      text = display.join.strip
      case instr.strip
      when /\A\s*REF\s+(\S+)/i
        xref(Regexp.last_match(1), text)
      when /\A\s*HYPERLINK\s+"?([^"\s]+)"?/i
        "link:#{Regexp.last_match(1)}[#{text}]"
      when /\A\s*(PAGEREF|PAGE|NUMPAGES|SEQ|NOTEREF)\b/i
        ""
      else
        text
      end
    end

    def simple_field(fld)
      text = fld.runs.map { |r| plain_run_text(r) }.join.strip
      render_field(fld.instr.to_s, [text])
    end

    def xref(bookmark_name, text)
      target = @anchor_for_bookmark[bookmark_name] || BOOKMARK_OVERRIDES[bookmark_name]
      unless target
        if DROP_LINKS.include?(bookmark_name)
          note_once("orphaned link '#{bookmark_name}' rendered as plain text: #{text[0, 40].inspect}")
          return text
        end
        warn_once("unresolved internal reference to bookmark #{bookmark_name}")
        return text
      end
      text.empty? ? "<<#{target}>>" : "<<#{target},#{text}>>"
    end

    def hyperlink_segments(link, cell: false)
      segs = link.runs.flat_map { |r| run_segments(r, cell: cell) }
      text = join_segments(segs, cell: cell)
      return Segment.new(raw: xref(link.anchor, text.strip)) if link.anchor

      url = @rels[link.id]&.fetch(:target)
      if url.nil? || url.empty?
        warn_once("hyperlink #{link.id} without target; text kept")
        Segment.new(raw: text)
      elsif url =~ /\Ahttps?:\/\//
        Segment.new(raw: "link:#{url}[#{text}]")
      else
        warn_once("non-external hyperlink relationship #{link.id}")
        Segment.new(raw: text)
      end
    end

    # The Word TOC's cached entries are internal-anchor hyperlink
    # paragraphs with dotted leaders or a trailing page number; Metanorma
    # renders its own table of contents, so they are dropped. External
    # (relationship-targeted) hyperlink-only paragraphs - e.g. the GEBCO
    # reference in Annex D - are content and must survive.
    def toc_entry_paragraph?(para)
      links = Array(para.hyperlinks)
      return false if links.empty? || links.any? { |l| l.anchor.nil? }

      text = links.map { |l| l.runs.map { |r| plain_run_text(r) }.join }.join(" ")
      text =~ /(\.{4,}|…{2,})|\s(?:[ivxlcdm]+|\d+)\z/i
    end

    def plain_run_text(run)
      parts = []
      each_named(run, RUN_CHILDREN) do |name, item|
        case name
        when "t" then parts << item.content.to_s
        when "br" then parts << " "
        when "tab" then parts << " "
        when "noBreakHyphen" then parts << "-"
        end
      end
      parts.join
    end

    def run_segments(run, cell: false)
      props = run.properties
      bold = on_off(props&.bold)
      italic = on_off(props&.italic)
      valign = props&.vertical_align&.value
      segs = []
      each_named(run, RUN_CHILDREN) do |name, item|
        seg = Segment.new(bold: bold, italic: italic,
                          sup: valign == "superscript",
                          sub: valign == "subscript")
        case name
        when "t"
          seg.text = item.content.to_s
          segs << seg
        when "br"
          segs << Segment.new(raw: "\n")
        when "tab"
          seg.text = " "
          segs << seg
        when "noBreakHyphen"
          seg.text = "-"
          segs << seg
        when "drawing"
          segs.concat(Array(drawing_segments(item)))
        when "pict"
          warn_once("legacy VML picture skipped")
        when "sym"
          warn_once("symbol character skipped")
        end
      end
      segs << Segment.new(raw: footnote_macro(run.footnote_reference)) if run.footnote_reference
      segs << Segment.new(raw: endnote_macro(run.endnote_reference)) if run.endnote_reference
      segs
    end

    def footnote_macro(ref)
      content = notes_text(@doc.footnotes, ref.id)
      content.empty? ? "" : "footnote:fn#{ref.id}[#{escape_macro_text(content)}]"
    end

    def endnote_macro(ref)
      content = notes_text(@doc.endnotes, ref.id)
      content.empty? ? "" : "footnote:en#{ref.id}[#{escape_macro_text(content)}]"
    end

    def escape_macro_text(text)
      text.gsub(/([\[\]\\*_])/, "\\\\\\1")
    end

    def notes_text(container, id)
      entries = container.respond_to?(:footnote_entries) ? container.footnote_entries : []
      entry = Array(entries).find { |e| e.id.to_s == id.to_s }
      return "" unless entry

      Array(entry.paragraphs).map { |p| render_inline(p).strip.gsub(/\s+/, " ") }
        .reject(&:empty?).join(" ")
    end

    def drawing_segments(drawing)
      rid = picture_rid(drawing)
      unless rid
        warn_once("drawing without extractable picture (chart/shape) skipped")
        return []
      end
      img = extract_image(rid)
      img ? [Segment.new(raw: "image:#{img[:name]}#{img[:ext]}[]")] : []
    end

    def picture_rid(drawing)
      pic = drawing.inline&.graphic&.graphic_data&.picture ||
            drawing.anchor&.graphic&.graphic_data&.picture
      pic&.blip_fill&.blip&.embed
    end

    def extract_image(rid, name = nil)
      rel = @rels[rid]
      unless rel
        warn_once("relationship #{rid} for image not found")
        return nil
      end
      target = URI.decode_www_form_component(rel[:target])
      zip_path = target.start_with?("/") ? target[1..] : "word/#{target}"
      entry = @zip.find_entry(zip_path)
      unless entry
        warn_once("media entry #{zip_path} not in package")
        return nil
      end
      @fig_seq += 1
      name ||= "image-#{@fig_seq}"
      img = { name: name, ext: File.extname(target),
              data: entry.get_input_stream.read }
      @images << img
      img
    end

    def join_segments(segs, cell: false)
      merged = []
      segs.each do |s|
        unless s.is_a?(Segment)
          str = s.to_s
          merged << Segment.new(raw: str) unless str.empty?
          next
        end
        next if s.raw.nil? && (s.text.nil? || s.text.empty?)

        if s.raw
          merged << s
        elsif (prev = merged.last) && prev.raw.nil? &&
              prev.bold == s.bold && prev.italic == s.italic &&
              prev.sup == s.sup && prev.sub == s.sub
          prev.text = prev.text.to_s + s.text.to_s
        else
          merged << s.dup
        end
      end
      merged.map { |s| render_segment(s, cell: cell) }.join
    end

    def render_segment(s, cell: false)
      return s.raw.to_s if s.raw

      t = s.text.to_s
      return "" if t.strip.empty?

      t = t.tr("|", "❘") if cell && t.include?("|")
      lead = t[/\A[  \s]*/]
      trail = t[/[  \s]*\z/]
      core = t.strip
      core = core.gsub(" ", "{nbsp}") if (s.sup || s.sub) && core.include?(" ")
      core = "^#{core}^" if s.sup
      core = "~#{core}~" if s.sub
      core = "*#{core}*" if s.bold
      core = "_#{core}_" if s.italic
      "#{lead}#{core}#{trail}"
    end

    # -------------------------------------------------- block rendering

    def render_blocks(blocks, out)
      prev_type = nil
      blocks.each do |b|
        consecutive_list = b.type == :list_item && prev_type == :list_item
        out << "" if !out.empty? && !consecutive_list &&
                    !%i[skip].include?(prev_type)
        # Anchors held by contentless blocks (bookmark-only paragraphs)
        # must sit immediately above the next block or they do not bind.
        unless @pending_anchors.empty?
          @pending_anchors.each { |id| out << "[[#{id}]]" }
          @pending_anchors.clear
        end
        send("render_#{b.type}", b, out)
        prev_type = b.type
      end
      # Leftover anchors carry into the next rendered section: section
      # boundaries fall between an anchor holder and its target block
      # (e.g. the annex bookmark holders before each annex note).
      @pending_anchors
    end

    def render_skip(_b, _out); end

    def render_front_heading(b, out)
      out << "[.preface]"
      out << "[[#{b.anchor}]]"
      out << "== #{sentence_case_heading(render_inline(b.para).strip)}"
    end

    # Sources carry sentence case; case titlization happens only at
    # rendering. Word headings arrive ALL-CAPS or Title Case - normalize
    # to sentence case, keeping acronyms, numbered designators (C.1,
    # D.3.1), and annex/chapter letters (Annex A).
    HEADING_ACRONYMS = %w[IHO GNSS TVU THU TPU INT ISO BAG GEBCO S-44 S-32].freeze

    def sentence_case_heading(text)
      words = text.split(" ", -1)
      out = []
      cap_next = true
      words.each_with_index do |w, i|
        prev = i.zero? ? "" : out[i - 1]
        core = w[/[A-Za-z][A-Za-z0-9\-]*/] || ""
        token = w.gsub(/[^A-Za-z0-9.\-]/, "")
        if HEADING_ACRONYMS.include?(core) ||
           token.match?(/\A[A-Z]\.\d(\.\d)*\z/) ||
           (core.match?(/\A[A-Z]\z/) && prev.downcase.match?(/\A(annex|chapter)\b/))
          out << w
          cap_next = true
        elsif cap_next
          out << w.downcase.sub(/[a-z]/) { |c| c.upcase }
          cap_next = false
        else
          out << w.downcase
        end
      end
      out.join(" ")
    end

    def render_heading(b, out)
      out << "[[#{b.anchor}]]"
      text = sentence_case_heading(render_inline(b.para).strip)
      # a Word paragraph that bolded the entire heading (D.4) carries a
      # redundant whole-heading marker - headings are styled already
      text = text.sub(/\A\*(.+)\*\z/, '\1')
      out << "#{'=' * b.level} #{text}"
    end

    def render_body(b, out)
      text = render_inline(b.para)
      if text.strip.empty?
        # Bookmark-only paragraph: hold its anchors for the next block.
        @pending_anchors.concat(b.anchors)
        return
      end

      b.anchors.each { |id| out << "[[#{id}]]" }
      # Inline OMML objects consumed by render_inline (element_order
      # yields them for some paragraphs): hoist stem:[...] segments out
      # of the text into a display stem block above it.
      if text.include?("stem:[")
        stems = []
        text = text.gsub(/(?:\s*)stem:\[[^\]]*\]/) do
          stems << Regexp.last_match(0).strip.sub(/\Astem:\[/, "").sub(/\]\z/, "")
          ""
        end
        unless stems.empty?
          out << "[stem]"
          out << "++++"
          out << stems.join("\n")
          out << "++++"
          out << ""
        end
      end
      # "Where" definition lines (" *a* represents ..."): metanorma binds
      # a star list after a stem block as the formula's definitions.
      text = "* #{text.lstrip}" if text.match?(/\A\s+\*/)
      out << hardbreaks(text)
    end

    def render_formula(b, out)
      b.anchors.each { |id| out << "[[#{id}]]" }
      math = next_formula_asciimath
      if math.nil?
        warn_once("display formula dropped (conversion failed)")
        return
      end
      out << "[stem]"
      out << "++++"
      out << math
      out << "++++"
    end

    def render_list_item(b, out)
      marker = b.fmt == "bullet" ? "*" * (b.ilvl + 1) : "." * (b.ilvl + 1)
      text = hardbreaks(render_inline(b.para))
      out << "#{marker} #{text}".rstrip
    end

    # Captions that did not attach to a figure/table fall back to body text.
    def render_caption(b, out)
      out << hardbreaks(render_inline(b.para))
    end

    def render_figure(b, out)
      b.anchors.each { |id| out << "[[#{id}]]" }
      out << "[[#{b.anchor}]]"
      cap = caption_body(b.caption, "figure")
      out << ".#{cap}" unless cap.empty?
      base = cap.empty? ? nil : "figure-#{slugify(cap)}"
      b.images.each_with_index do |d, i|
        name = base ? (i.zero? ? base : "#{base}-#{i + 1}") : nil
        img = extract_image(picture_rid(d), name) if picture_rid(d)
        out << "image::#{img[:name]}#{img[:ext]}[]" if img
      end
    end

    # Nested tables (a table inside a table cell) must use the "!" cell
    # separator and "!===" delimiters - a "|" table inside a "|" table
    # would terminate the outer one.
    def render_table(b, out, delim: "|", nested: false)
      tbl = b.table
      unless nested
        out << "[[#{b.anchor}]]"
        cap = caption_body(b.caption, "table")
        out << ".#{cap}" unless cap.empty?
      end
      cols = table_columns(tbl)
      out << %([cols="#{Array.new(cols, 'a').join(',')}"]) unless nested
      out << "#{delim}==="
      tbl.rows.each_with_index do |row, r|
        out << render_row(row, cols, delim)
      end
      out << "#{delim}==="
    end

    def colspan(cell)
      c = cell.properties&.grid_span&.value.to_i
      c.zero? ? 1 : c
    end

    def table_columns(tbl)
      # tblGrid can understate the real width when producers emit rows
      # whose gridSpan sums exceed the declared gridCol count; the widest
      # row is the truth asciidoctor must tile against.
      n = Array(tbl.grid&.columns).size
      widest = tbl.rows.map { |r| r.cells.sum { |c| colspan(c) } }.max
      [[n, widest || 1].max, 1].max
    end

    # Every Word cell is emitted, one per line: vertically merged
    # continuation cells render as the (visually empty) cells they are,
    # which tiles each row to the declared grid without rowspan
    # arithmetic. Ragged rows are padded/trimmed to the grid; every
    # adjustment is reported for the editorial pass.
    def render_row(row, cols, delim)
      out_cells = row.cells.map do |cell|
        { text: render_cell(cell, delim),
          span: colspan(cell) }
      end

      consumed = out_cells.sum { |c| c[:span] }
      if consumed < cols
        note_once("table row padded with empty cells to fill the grid")
        (cols - consumed).times { out_cells << { text: delim.to_s, span: 1 } }
      elsif consumed > cols
        note_once("table row exceeded the declared grid; extra cells merged into the last cell")
        keep = []
        fill = 0
        out_cells.each do |c|
          if fill < cols
            keep << c
            fill += c[:span]
          else
            keep.last[:text] = "#{keep.last[:text]}\n\n#{c[:text]}"
          end
        end
        out_cells = keep
      end

      out_cells.map { |c| c[:text] }.join("\n")
    end

    def render_cell(cell, delim = "|")
      paras = Array(cell.paragraphs)
      nested = Array(cell.tables)
      header = header_cell?(cell)
      complex = paras.size > 1 || paras.any? { |p| numpr(p) } || nested.any?
      prefix = +""
      cs = colspan(cell)
      prefix << "#{cs}+" if cs > 1
      prefix << "a" if complex
      prefix << "h" if header && !complex

      body = if nested.any?
               inner = nested.map { |t| nested_table_lines(t) }.join("\n\n")
               parts = paras.map { |p| cell_paragraph(p) }.map(&:strip).reject(&:empty?)
               (parts << inner).join("\n\n")
             elsif complex
               paras.map { |p| cell_paragraph(p) }.map(&:strip).reject(&:empty?).join("\n\n")
             else
               paras.map { |p| render_inline(p, cell: true).strip }
                 .reject(&:empty?).join(" ")
             end
      "#{prefix}#{delim}#{body}"
    end

    def cell_paragraph(p)
      num = numpr(p)
      if num
        fmt = list_format(num.first, num.last)
        marker = fmt == "bullet" ? "*" * (num.last + 1) : "." * (num.last + 1)
        "#{marker} #{render_inline(p, cell: true)}"
      else
        hardbreaks(render_inline(p, cell: true))
      end
    end

    def header_cell?(cell)
      paras = Array(cell.paragraphs)
      text = paras.map { |p| p.text }.join.strip
      return false if text.empty?

      paras.all? do |p|
        runs = Array(p.runs)
        next true if runs.empty?

        runs.all? do |r|
          on_off(r.properties&.bold) ||
            Array(r.text).map(&:content).join.strip.empty?
        end
      end
    end

    def nested_table_lines(tbl)
      buf = []
      render_table(Block.new(type: :table, table: tbl), buf, delim: "!", nested: true)
      buf.join("\n")
    end

    def hardbreaks(text)
      text.split("\n", -1).map do |line|
        # A line of only dashes is an AsciiDoc delimiter; defuse it.
        line.match?(/\A-+\s*\z/) ? " #{line}" : line
      end.join(" +\n")
    end

    # ---------------------------------------------------------- output

    # Annex promotion: the source docx flattens Annexes A-D as Heading2
    # content under the "Tables and Specification Matrix" chapter.
    # Boundaries, verified against the published edition structure
    # (metanorma/mn-samples-iho s44 transcription):
    # - Annex A ("Matrix Guidance") opens at the Heading2 "Introduction"
    #   that follows the "MATRIX" heading;
    # - Annexes B, C, D each open at their "This annex is not an
    #   integral part" note, which precedes their B.n/C.n/D.n clauses.
    def split_sections
      sections = []
      chapter_no = 0
      annex_a_pending = false
      annex_a_started = false
      annex_seq = ANNEX_SEQUENCE.dup
      @blocks.each do |b|
        next if b.type == :skip

        if b.type == :front_heading
          sections << { file: "00-front-matter.adoc", blocks: [] } unless
            sections.any? { |s| s[:file] == "00-front-matter.adoc" }
          sections.detect { |s| s[:file] == "00-front-matter.adoc" }[:blocks] << b
          next
        end

        if b.type == :heading
          title = b.para.text.strip
          if b.level == 2
            chapter_no += 1
            sections << { file: format("%02d-%s.adoc", chapter_no, slugify(title)),
                          blocks: [] }
          elsif title.casecmp?("MATRIX")
            annex_a_pending = true
          elsif annex_a_pending && title.casecmp?("Introduction")
            annex_a_started = true
            annex_a_pending = false
            sections << { file: ANNEX_A[:file], annex_anchor: ANNEX_A[:anchor], annex_title: ANNEX_A[:title], blocks: [] }
            sections.last[:blocks] << b
            next
          end
        end

        # annex boundary sentence ("Note: This annex is not an integral
        # part...") is an ordinary body paragraph in the source - match on
        # text, not on a note block type
        if !annex_seq.empty? &&
           b.para&.text&.match?(/This annex is .*not an integral part/i)
          annex = annex_seq.shift
          sections << { file: annex[:file], annex_anchor: annex[:anchor], annex_title: annex[:title], blocks: [] }
        end

        if sections.empty?
          # Content before the first heading: keep with front matter.
          front = sections.detect { |s| s[:file] == "00-front-matter.adoc" }
          unless front
            sections << { file: "00-front-matter.adoc", blocks: [] }
            front = sections.last
          end
          next front[:blocks] << b if b.type != :skip
        end
        sections.last[:blocks] << b if sections.last && b.type != :skip
      end
      note_once("annexes A-D promoted to [appendix] sections") if annex_a_started
      sections
    end

    def write_output
      sections = split_sections
      FileUtils.mkdir_p(File.join(@out_dir, "sections"))
      FileUtils.mkdir_p(File.join(@out_dir, "images"))
      includes = []
      sections.each do |sec|
        out = []
        render_blocks(sec[:blocks], out)
        if sec[:annex_title]
          # Synthesized annex heading: the docx flattens the annex title
          # away, leaving only its numbered sub-clauses (B.1, C.2, ...).
          pre = ["[[#{sec[:annex_anchor]}]]",
                 "[appendix]",
                 "== #{sec[:annex_title]}",
                 ""]
          out = pre + out
        end
        content = out.join("\n").gsub(/\n{3,}/, "\n\n").strip
        next includes << sec[:file] if content.empty?

        File.write(File.join(@out_dir, "sections", sec[:file]), content + "\n")
        includes << sec[:file]
      end
      write_images
      write_document_adoc(includes)
      File.write(File.join(@out_dir, "conversion-report.txt"),
                 (["@conversion warnings:"] + @warnings +
                  ["", "notes:"] + @notes +
                  ["#{@formula_count} OMML formula(s) converted to stem blocks via plurimath",
                   "#{@math_queue.size} OMML fragment(s) had no corresponding paragraph object and were not converted",
                   "#{@math_skipped} inline SDT content block(s) skipped"]).join("\n") + "\n")
    end

    def write_images
      written = {}
      @images.each do |img|
        key = img[:name] + img[:ext].downcase
        # Identical media content (duplicated rels): keep the first name.
        next if written.key?(img[:data].hash)

        written[img[:data].hash] = key
        File.binwrite(File.join(@out_dir, "images", key), img[:data])
      end
    end

    def write_document_adoc(includes)
      a = DOCUMENT_ATTRIBUTES
      header = []
      header << "= #{a[:title]}"
      header << ":series: #{a[:series]}"
      header << ":docnumber: #{a[:docnumber]}"
      header << ":doctype: #{a[:doctype]}"
      header << ":edition: #{a[:edition]}"
      header << ":language: #{a[:language]}"
      header << ":published-date: #{a[:published_date]}"
      header << ":copyright-year: #{a[:copyright_year]}"
      header << ":status: #{a[:status]}"
      header << ":committee: #{a[:committee]}"
      header << ":toclevels: 3"
      header << ":mn-document-class: iho"
      header << ":mn-output-extensions: xml,html,doc,pdf,rxl"
      header << ":local-cache-only:"
      header << ":data-uri-image:"
      header << ":imagesdir: images"
      header << ""
      header << "// Cover photograph extracted from the source document;" \
               " the metanorma-iho flavor renders the publication cover" \
               " from the bibliographic metadata above."
      header << ""
      includes.each do |f|
        header << "include::sections/#{f}[]"
        header << ""
      end
      File.write(File.join(@out_dir, "document.adoc"), header.join("\n") + "\n")
    end
  end
end

if $PROGRAM_NAME == __FILE__
  if ARGV.size != 2
    warn "usage: #{File.basename($0)} input.docx OUT_DIR"
    exit 1
  end

  input, out_dir = ARGV
  FileUtils.mkdir_p(out_dir)
  converter = S44DocxToMn::Converter.new(input, out_dir)
  converter.run
  warn "#{converter.warnings.size} warning(s); see #{File.join(out_dir, 'conversion-report.txt')}"
end
