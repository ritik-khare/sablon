require 'open-uri'

module Sablon
  module Content
    module TextHelpers
      private

      def preserve_space!(text_node, text)
        return unless text.match?(/\A\s|\s\z|\s{2,}/)
        text_node['xml:space'] = 'preserve'
      end
    end

    class << self
      def wrap(value)
        case value
        when Sablon::Content
          value
        else
          if type = type_wrapping(value)
            type.new(value)
          else
            raise ArgumentError, "Could not find Sablon content type to wrap #{value.inspect}"
          end
        end
      end

      def make(type_id, *args)
        if types.key?(type_id)
          types[type_id].new(*args)
        else
          raise ArgumentError, "Could not find Sablon content type with id '#{type_id}'"
        end
      end

      def register(content_type)
        types[content_type.id] = content_type
      end

      def remove(content_type_or_id)
        types.delete_if {|k,v| k == content_type_or_id || v == content_type_or_id }
      end

      private
      def type_wrapping(value)
        types.values.reverse.detect { |type| type.wraps?(value) }
      end

      def types
        @types ||= {}
      end
    end

    # Handles simple text replacement of fields in the template
    class String < Struct.new(:string)
      include Sablon::Content
      include TextHelpers
      def self.id; :string end
      def self.wraps?(value)
        value.respond_to?(:to_s)
      end

      def initialize(value)
        super value.to_s
      end

      def append_to(paragraph, display_node, env)
        string.scan(/[^\n]+|\n/).reverse.each do |part|
          if part == "\n"
            display_node.add_next_sibling Nokogiri::XML::Node.new "w:br", display_node.document
          else
            text_part = display_node.dup
            text_part.content = part
            preserve_space!(text_part, part)
            display_node.add_next_sibling text_part
          end
        end
      end
    end

    # Converts newlines into paragraph breaks (w:p nodes)
    class Paragraphs < Struct.new(:string)
      include Sablon::Content
      include TextHelpers
      def self.id; :paragraphs end
      def self.wraps?(value) false end

      def initialize(value)
        super value.to_s
      end

      def append_to(paragraph, display_node, env)
        lines = string.split(/\r?\n/, -1)
        return if lines.empty?

        display_run = display_node.parent
        trailing_nodes = collect_trailing_nodes(display_node, display_run)
        num_pr = find_num_pr(paragraph)

        first_part = display_node.dup
        first_part.content = lines[0]
        preserve_space!(first_part, lines[0])
        display_node.add_next_sibling first_part

        return if lines.length == 1

        new_paragraphs = lines[1..-1].map do |line|
          build_paragraph(paragraph, display_node, display_run, env, line, num_pr)
        end

        if trailing_nodes.any?
          trailing_nodes.each { |node| new_paragraphs.last.add_child(node) }
        end

        new_paragraphs.reverse_each { |para| paragraph.add_next_sibling para }
      end

      private

      def build_paragraph(paragraph, display_node, display_run, env, text, num_pr)
        new_para = Nokogiri::XML::Node.new('w:p', paragraph.document)
        ppr = paragraph.at_xpath('./w:pPr')
        ppr_dup = ppr ? ppr.dup : Nokogiri::XML::Node.new('w:pPr', paragraph.document)
        # Avoid creating new list items when the source paragraph is numbered.
        ppr_dup.at_xpath('./w:numPr')&.remove
        apply_list_indentation!(ppr_dup, paragraph, env, num_pr)
        new_para.add_child(ppr_dup) if ppr || ppr_dup.children.any?

        run = Nokogiri::XML::Node.new('w:r', paragraph.document)
        rpr = display_run.at_xpath('./w:rPr')
        run.add_child(rpr.dup) if rpr

        if num_pr
          run.add_child(Nokogiri::XML::Node.new('w:tab', paragraph.document))
        end

        text_node = display_node.dup
        text_node.content = text
        preserve_space!(text_node, text)
        run.add_child(text_node)

        new_para.add_child(run)
        new_para
      end

      def collect_trailing_nodes(display_node, display_run)
        nodes = []
        suffix_nodes = display_node.xpath('following-sibling::*').to_a
        suffix_nodes.each(&:remove)

        if suffix_nodes.any?
          trailing_run = Nokogiri::XML::Node.new('w:r', display_node.document)
          rpr = display_run.at_xpath('./w:rPr')
          trailing_run.add_child(rpr.dup) if rpr
          suffix_nodes.each { |node| trailing_run.add_child(node) }
          nodes << trailing_run
        end

        following_runs = display_run.xpath('following-sibling::*').to_a
        following_runs.each(&:remove)
        following_runs.each { |node| nodes << node }

        nodes
      end

      def apply_list_indentation!(ppr_node, paragraph, env, num_pr)
        existing_ind = ppr_node.at_xpath('./w:ind') || ppr_node.at_xpath("./*[local-name()='ind']")
        return if existing_ind && !ind_blank?(existing_ind)
        return unless env && env.template

        ind, tabs = list_level_indentation(paragraph, env, num_pr)
        if ind
          normalize_continuation_indent!(ind)
          existing_ind&.remove
          ppr_node.add_child(ind.dup)
        end
        if tabs
          ppr_node.at_xpath('./w:tabs')&.remove
          ppr_node.at_xpath("./*[local-name()='tabs']")&.remove
          ppr_node.add_child(tabs.dup)
        end
      end

      def list_level_indentation(paragraph, env, num_pr)
        if num_pr
          num_id = w_attr_val(num_pr.at_xpath("./*[local-name()='numId']"))
          ilvl = w_attr_val(num_pr.at_xpath("./*[local-name()='ilvl']")) || '0'
          if num_id
            numbering_doc = env.document.zip_contents['word/numbering.xml']
            if numbering_doc.is_a?(Nokogiri::XML::Document)
              num = numbering_doc.at_xpath("//*[local-name()='num' and @*[local-name()='numId']='#{num_id}']")
              abstract_id = w_attr_val(num&.at_xpath("./*[local-name()='abstractNumId']"))
              if abstract_id
                lvl = numbering_doc.at_xpath("//*[local-name()='abstractNum' and @*[local-name()='abstractNumId']='#{abstract_id}']/*[local-name()='lvl' and @*[local-name()='ilvl']='#{ilvl}']")
                if lvl
                  ind = lvl.at_xpath(".//*[local-name()='pPr']/*[local-name()='ind']")
                  tabs = lvl.at_xpath(".//*[local-name()='pPr']/*[local-name()='tabs']")
                  return [ind, tabs] if ind || tabs
                end
              end
            end
          end
        end

        style_id = w_attr_val(paragraph.at_xpath('./w:pPr/w:pStyle')) ||
                   w_attr_val(paragraph.at_xpath(".//*[local-name()='pStyle']"))
        return [nil, nil] unless style_id

        styles_doc = env.document.zip_contents['word/styles.xml']
        return [nil, nil] unless styles_doc.is_a?(Nokogiri::XML::Document)

        style = styles_doc.at_xpath("//*[local-name()='style' and @*[local-name()='styleId']='#{style_id}']")
        return [nil, nil] unless style

        ind = style.at_xpath(".//*[local-name()='pPr']/*[local-name()='ind']")
        tabs = style.at_xpath(".//*[local-name()='pPr']/*[local-name()='tabs']")
        [ind, tabs]
      end

      def w_attr_val(node, name = 'val')
        return unless node
        attr = node.attributes.values.find { |a| a.name == name }
        attr&.value
      end

      def ind_blank?(ind_node)
        left = w_attr_val(ind_node, 'left')
        hanging = w_attr_val(ind_node, 'hanging')
        first_line = w_attr_val(ind_node, 'firstLine')
        [left, hanging, first_line].all? { |v| v.nil? || v == '0' }
      end

      def normalize_continuation_indent!(ind_node)
        left = w_attr_val(ind_node, 'left')
        start = w_attr_val(ind_node, 'start')
        if left && start.nil?
          ind_node['w:start'] = left
          ind_node.attribute_nodes.each do |attr|
            attr.remove if attr.name == 'left'
          end
        end

        ind_node.attribute_nodes.each do |attr|
          next unless %w[firstLine].include?(attr.name)
          attr.remove
        end
      end

      def find_num_pr(paragraph)
        paragraph.at_xpath('./w:pPr/w:numPr') ||
          paragraph.at_xpath(".//*[local-name()='numPr']")
      end
    end

    # handles direct addition of WordML to the document template
    class WordML < Struct.new(:xml)
      include Sablon::Content
      def self.id; :word_ml end
      def self.wraps?(value) false end

      def initialize(value)
        super Nokogiri::XML.fragment(value)
      end

      def append_to(paragraph, display_node, env)
        # if all nodes are inline then add them to the existing paragraph
        # otherwise replace the paragraph with the new content.
        if all_inline?
          pr_tag = display_node.parent.at_xpath('./w:rPr')
          add_siblings_to(display_node.parent, pr_tag)
          display_node.parent.remove
        else
          add_siblings_to(paragraph)
          paragraph.remove
        end
      end

      # This allows proper equality checks with other WordML content objects.
      # Due to the fact the `xml` attribute is a live Nokogiri object
      # the default `==` comparison returns false unless it is the exact
      # same object being compared. This method instead checks if the XML
      # being added to the document is the same when the `other` object is
      # an instance of the WordML content class.
      def ==(other)
        if other.class == self.class
          xml.to_s == other.xml.to_s
        else
          super
        end
      end

      private

      # Returns `true` if all of the xml nodes to be inserted are
      def all_inline?
        (xml.children.map(&:node_name) - inline_tags).empty?
      end

      # Array of tags allowed to be a child of the w:p XML tag as defined
      # by the Open XML specification
      def inline_tags
        %w[w:bdo w:bookmarkEnd w:bookmarkStart w:commentRangeEnd
           w:commentRangeStart w:customXml
           w:customXmlDelRangeEnd w:customXmlDelRangeStart
           w:customXmlInsRangeEnd w:customXmlInsRangeStart
           w:customXmlMoveFromRangeEnd w:customXmlMoveFromRangeStart
           w:customXmlMoveToRangeEnd w:customXmlMoveToRangeStart
           w:del w:dir w:fldSimple w:hyperlink w:ins w:moveFrom
           w:moveFromRangeEnd w:moveFromRangeStart w:moveTo
           w:moveToRangeEnd w:moveToRangeStart m:oMath m:oMathPara
           w:pPr w:proofErr w:r w:sdt w:smartTag]
      end

      # Adds the XML to be inserted in the document as siblings to the
      # node passed in. Run properties are merged here because of namespace
      # issues when working with a document fragment
      def add_siblings_to(node, rpr_tag = nil)
        # Since Nokogiri 1.11.0 adding siblings is only possible for nodes
        # with a parent because the parent is used as the context node for
        # parsing markup.
        if !node.parent.nil?
          xml.children.reverse.each do |child|
            node.add_next_sibling child
            # merge properties
            next unless rpr_tag
            merge_rpr_tags(child, rpr_tag.children)
          end
        end
      end

      # Merges the provided properties into the run properties of the
      # node passed in. Properties are only added if they are not already
      # defined on the node itself.
      def merge_rpr_tags(node, props)
        # first assert that all child runs (w:r tags) have a w:rPr tag
        node.xpath('.//w:r').each do |child|
          child.prepend_child '<w:rPr></w:rPr>' unless child.at_xpath('./w:rPr')
        end
        #
        # merge run props, only adding them if they aren't already defined
        node.xpath('.//w:rPr').each do |pr_tag|
          existing = pr_tag.children.map(&:node_name)
          props.map { |pr| pr_tag << pr unless existing.include? pr.node_name }
        end
      end
    end

    # Handles conversion of HTML -> WordML and addition into template
    class HTML < Struct.new(:html_content)
      include Sablon::Content
      def self.id; :html end
      def self.wraps?(value) false end

      def initialize(value)
        super value
      end

      def append_to(paragraph, display_node, env)
        converter = HTMLConverter.new
        word_ml = WordML.new(converter.process(html_content, env))
        word_ml.append_to(paragraph, display_node, env)
      end
    end

    # Handles reading image data and inserting it into the document
    class Image < Struct.new(:name, :data, :properties)
      attr_reader :rid_by_file
      attr_accessor :local_rid

      def self.id; :image end
      def self.wraps?(value) false end

      def inspect
        "#<Image #{name}:#{@rid_by_file}>"
      end

      def initialize(source, attributes = {})
        attributes = Hash[attributes.map { |k, v| [k.to_s, v] }]
        # If the source object is readable, use it as such otherwise open
        # and read the content
        if source.respond_to?(:read)
          name, img_data = process_readable(source, attributes)
        else
          name = File.basename(source)
          img_data = IO.binread(source)
        end
        #
        super name, img_data
        @attributes = attributes
        @properties = @attributes.fetch("properties", {})

        # rId's are separate for each XML file but I want to be able
        # to reuse the actual image file itself.
        @rid_by_file = {}
      end

      def width
        return unless (width_str = @properties[:width])
        convert_to_emu(width_str)
      end

      def height
        return unless (height_str = @properties[:height])
        convert_to_emu(height_str)
      end

      def append_to(paragraph, display_node, env) end

      private

      # Reads the data and attempts to find a filename from either the
      # attributes hash or a #filename method on the source object itself.
      # A filename is required inorder for MS Word to know the content type.
      def process_readable(source, attributes)
        if attributes['filename']
          name = attributes['filename']
        elsif source.respond_to?(:filename)
          name = source.filename
        else
          begin
            name = File.basename(source)
          rescue TypeError
            raise ArgumentError, "Error: Could not determine filename from source, try: `Sablon.content(readable_obj, filename: '...')`"
          end
        end
        #
        [File.basename(name), source.read]
      end

      # Convert centimeters or inches to Word specific emu format
      def convert_to_emu(dim_str)
        value, unit = dim_str.match(/(^\.?\d+\.?\d*)(\w+)/).to_a[1..-1]
        value = value.to_f

        if unit == "cm"
          value = value * 360000
        elsif unit == "in"
          value = value * 914400
        else
          throw ArgumentError, "Unsupported unit '#{unit}', only 'cm' and 'in' are permitted."
        end

        value.round()
      end
    end

    register Sablon::Content::String
    register Sablon::Content::Paragraphs
    register Sablon::Content::WordML
    register Sablon::Content::HTML
    register Sablon::Content::Image
  end
end
